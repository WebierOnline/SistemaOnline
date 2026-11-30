VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form VendasAluguel_Consulta 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "CONSULTA DE VENDAS E ALUGUÉIS"
   ClientHeight    =   9830
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   13215
   Icon            =   "VendasAluguel_Consulta.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9830
   ScaleWidth      =   13215
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame8 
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
      Height          =   2355
      Left            =   60
      TabIndex        =   26
      Top             =   720
      Width           =   13095
      Begin VB.Frame frmFiltro1 
         Height          =   2055
         Left            =   5700
         TabIndex        =   32
         Top             =   180
         Width           =   7275
         Begin VB.TextBox txtCodFunc 
            Appearance      =   0  'Flat
            Height          =   195
            Left            =   4440
            TabIndex        =   38
            Top             =   840
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.TextBox txtCodCliente 
            Appearance      =   0  'Flat
            Height          =   195
            Left            =   3780
            TabIndex        =   37
            Top             =   780
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.ComboBox cboMes 
            Height          =   315
            Left            =   120
            TabIndex        =   6
            Top             =   420
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.ComboBox cboAno 
            Height          =   315
            Left            =   1500
            Sorted          =   -1  'True
            TabIndex        =   7
            Top             =   420
            Visible         =   0   'False
            Width           =   1155
         End
         Begin VB.TextBox txtCodigo 
            Appearance      =   0  'Flat
            Height          =   315
            Left            =   120
            TabIndex        =   36
            Top             =   420
            Visible         =   0   'False
            Width           =   1155
         End
         Begin VB.ComboBox cboVendedor 
            Height          =   315
            Left            =   120
            TabIndex        =   5
            Top             =   1020
            Visible         =   0   'False
            Width           =   4965
         End
         Begin VB.ComboBox cboCliente 
            Height          =   315
            Left            =   120
            TabIndex        =   35
            Top             =   1020
            Visible         =   0   'False
            Width           =   4965
         End
         Begin ChamaleonBtn.chameleonButton cmdCalendario2 
            Height          =   315
            Left            =   2500
            TabIndex        =   33
            Tag             =   "Calendario"
            Top             =   420
            Visible         =   0   'False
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
            MICON           =   "VendasAluguel_Consulta.frx":23D2
            PICN            =   "VendasAluguel_Consulta.frx":23EE
            PICH            =   "VendasAluguel_Consulta.frx":4741
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdCalendario1 
            Height          =   315
            Left            =   1020
            TabIndex        =   34
            Tag             =   "Calendario"
            Top             =   420
            Visible         =   0   'False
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
            MICON           =   "VendasAluguel_Consulta.frx":6A94
            PICN            =   "VendasAluguel_Consulta.frx":6AB0
            PICH            =   "VendasAluguel_Consulta.frx":8E03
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
            Left            =   120
            TabIndex        =   39
            Top             =   420
            Visible         =   0   'False
            Width           =   990
            _ExtentX        =   1746
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Format          =   "dd/mm/yy"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskFim 
            Height          =   315
            Left            =   1680
            TabIndex        =   40
            Top             =   420
            Visible         =   0   'False
            Width           =   990
            _ExtentX        =   1746
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            Format          =   "dd/mm/yy"
            PromptChar      =   "_"
         End
         Begin ChamaleonBtn.chameleonButton cmdCal1 
            Height          =   315
            Left            =   1320
            TabIndex        =   41
            Tag             =   "Calendario"
            Top             =   420
            Visible         =   0   'False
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
            MICON           =   "VendasAluguel_Consulta.frx":B156
            PICN            =   "VendasAluguel_Consulta.frx":B172
            PICH            =   "VendasAluguel_Consulta.frx":D4C5
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin MSMask.MaskEdBox mskData 
            Height          =   315
            Left            =   120
            TabIndex        =   42
            Top             =   420
            Visible         =   0   'False
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            PromptChar      =   "_"
         End
         Begin ChamaleonBtn.chameleonButton cmdLocalizar 
            Height          =   315
            Left            =   2940
            TabIndex        =   8
            Top             =   420
            Width           =   1215
            _ExtentX        =   2143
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
            MICON           =   "VendasAluguel_Consulta.frx":F818
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label lblData 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data::"
            Height          =   195
            Left            =   120
            TabIndex        =   51
            Top             =   180
            Visible         =   0   'False
            Width           =   435
         End
         Begin VB.Label lblMes 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Mês:"
            Height          =   195
            Left            =   120
            TabIndex        =   50
            Top             =   165
            Visible         =   0   'False
            Width           =   345
         End
         Begin VB.Label lblAno 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Ano:"
            Height          =   195
            Left            =   1515
            TabIndex        =   49
            Top             =   180
            Visible         =   0   'False
            Width           =   330
         End
         Begin VB.Label lblCodigo 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Pedido:"
            Height          =   195
            Left            =   120
            TabIndex        =   48
            Top             =   180
            Visible         =   0   'False
            Width           =   540
         End
         Begin VB.Label lblInicio 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data inicial:"
            Height          =   195
            Left            =   120
            TabIndex        =   47
            Top             =   180
            Visible         =   0   'False
            Width           =   825
         End
         Begin VB.Label lblFim 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data final:"
            Height          =   195
            Left            =   1680
            TabIndex        =   46
            Top             =   180
            Visible         =   0   'False
            Width           =   720
         End
         Begin VB.Label lblAte 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "até"
            Height          =   195
            Left            =   1380
            TabIndex        =   45
            Top             =   420
            Visible         =   0   'False
            Width           =   225
         End
         Begin VB.Label lblVendedor 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Vendedor(a):"
            Height          =   195
            Left            =   120
            TabIndex        =   44
            Top             =   780
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.Label lblClientes 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Clientes:"
            Height          =   195
            Left            =   120
            TabIndex        =   43
            Top             =   780
            Visible         =   0   'False
            Width           =   600
         End
      End
      Begin VB.Frame Frame1 
         Height          =   2055
         Left            =   120
         TabIndex        =   27
         Top             =   180
         Width           =   5475
         Begin VB.ComboBox cboTipo 
            Height          =   315
            Left            =   120
            TabIndex        =   0
            Top             =   420
            Width           =   2595
         End
         Begin VB.ComboBox cboFormaPgto 
            Height          =   315
            Left            =   2760
            TabIndex        =   4
            Top             =   1620
            Width           =   2595
         End
         Begin VB.ComboBox cboIndice 
            Height          =   315
            Left            =   120
            TabIndex        =   3
            Top             =   1620
            Width           =   2595
         End
         Begin VB.ComboBox cboCriterioSec 
            Enabled         =   0   'False
            Height          =   315
            Left            =   2760
            TabIndex        =   2
            Top             =   1020
            Width           =   2595
         End
         Begin VB.ComboBox cboCriterioPrinc 
            Height          =   315
            Left            =   120
            TabIndex        =   1
            Top             =   1020
            Width           =   2595
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Tipo:"
            Height          =   195
            Left            =   120
            TabIndex        =   57
            Top             =   180
            Width           =   360
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Forma de Pgto"
            Height          =   195
            Left            =   2760
            TabIndex        =   31
            Top             =   1380
            Width           =   1035
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Organizar por:"
            Height          =   195
            Left            =   120
            TabIndex        =   30
            Top             =   1380
            Width           =   990
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Consulta:"
            Height          =   195
            Left            =   120
            TabIndex        =   29
            Top             =   780
            Width           =   660
         End
         Begin VB.Label lblSubConsulta 
            AutoSize        =   -1  'True
            Caption         =   "Subconsulta:"
            Enabled         =   0   'False
            Height          =   195
            Left            =   2760
            TabIndex        =   28
            Top             =   780
            Width           =   930
         End
      End
   End
   Begin VB.PictureBox picAguarde 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   1095
      Left            =   4740
      Picture         =   "VendasAluguel_Consulta.frx":F834
      ScaleHeight     =   1095
      ScaleWidth      =   2895
      TabIndex        =   12
      Top             =   4320
      Visible         =   0   'False
      Width           =   2895
   End
   Begin VB.PictureBox Picture5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   675
      Left            =   60
      ScaleHeight     =   645
      ScaleWidth      =   13065
      TabIndex        =   9
      Top             =   0
      Width           =   13095
      Begin VB.Label Label33 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "CONSULTA DE VENDAS, OS E ALUGUÉIS"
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
         Left            =   1440
         TabIndex        =   10
         Top             =   180
         Width           =   7515
      End
      Begin VB.Image Image1 
         Height          =   585
         Left            =   240
         Picture         =   "VendasAluguel_Consulta.frx":1086C
         Stretch         =   -1  'True
         Top             =   0
         Width           =   900
      End
   End
   Begin MSFlexGridLib.MSFlexGrid Grid 
      Height          =   4635
      Left            =   60
      TabIndex        =   15
      Top             =   3120
      Width           =   13095
      _ExtentX        =   23098
      _ExtentY        =   8176
      _Version        =   393216
      ScrollBars      =   2
      SelectionMode   =   1
      Appearance      =   0
   End
   Begin ChamaleonBtn.chameleonButton cmdExibirProdutos 
      Height          =   315
      Left            =   60
      TabIndex        =   16
      Top             =   7800
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   556
      BTYPE           =   3
      TX              =   "DETALHAMENTO"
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
      MICON           =   "VendasAluguel_Consulta.frx":170B2
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdExibirParcelas 
      Height          =   315
      Left            =   2160
      TabIndex        =   17
      Top             =   7800
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   556
      BTYPE           =   3
      TX              =   "FINANCEIRO"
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
      MICON           =   "VendasAluguel_Consulta.frx":170CE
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
      Height          =   315
      Left            =   4260
      TabIndex        =   56
      Top             =   7800
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   556
      BTYPE           =   3
      TX              =   "IMPRIMIR"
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
      MICON           =   "VendasAluguel_Consulta.frx":170EA
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin VB.Shape Shape2 
      Height          =   735
      Left            =   8220
      Top             =   7800
      Width           =   2355
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Serviços:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   8460
      TabIndex        =   52
      Top             =   7860
      Width           =   630
   End
   Begin VB.Label lblTotalServicos 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   9180
      TabIndex        =   55
      Top             =   7860
      Width           =   1275
   End
   Begin VB.Label lblTotalProdutos 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   9180
      TabIndex        =   54
      Top             =   8160
      Width           =   1275
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Produtos:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   8460
      TabIndex        =   53
      Top             =   8160
      Width           =   675
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Desconto:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   10920
      TabIndex        =   25
      Top             =   8460
      Width           =   690
   End
   Begin VB.Label lblTotalDesc 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   11640
      TabIndex        =   24
      Top             =   8460
      Width           =   1275
   End
   Begin VB.Label lblTotalAcresc 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   11640
      TabIndex        =   23
      Top             =   8760
      Width           =   1275
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Acréscimo:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   10800
      TabIndex        =   22
      Top             =   8760
      Width           =   780
   End
   Begin VB.Label lblSubtotalBruto 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   11640
      TabIndex        =   21
      Top             =   9060
      Width           =   1275
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   11220
      TabIndex        =   20
      Top             =   9060
      Width           =   375
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Subtotal:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   10980
      TabIndex        =   19
      Top             =   8160
      Width           =   615
   End
   Begin VB.Label lblSubtotal 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   11640
      TabIndex        =   18
      Top             =   8160
      Width           =   1275
   End
   Begin VB.Label lblQtda 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   11640
      TabIndex        =   14
      Top             =   7860
      Width           =   1275
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Quant.:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   11100
      TabIndex        =   13
      Top             =   7860
      Width           =   495
   End
   Begin VB.Shape Shape1 
      Height          =   1635
      Left            =   10620
      Top             =   7800
      Width           =   2355
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   195
      Left            =   4620
      TabIndex        =   11
      Top             =   8340
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Shape Shape3 
      Height          =   1035
      Left            =   8220
      Top             =   8580
      Width           =   2355
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Balcão:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   8460
      TabIndex        =   58
      Top             =   8640
      Width           =   510
   End
   Begin VB.Label lblTotalBalcao 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   9180
      TabIndex        =   59
      Top             =   8640
      Width           =   1275
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Oficina:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   8460
      TabIndex        =   60
      Top             =   8940
      Width           =   525
   End
   Begin VB.Label lblTotalOficina 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   9180
      TabIndex        =   61
      Top             =   8940
      Width           =   1275
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Aluguel:"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   8460
      TabIndex        =   62
      Top             =   9240
      Width           =   630
   End
   Begin VB.Label lblTotalAluguel 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      BorderStyle     =   1  'Fixed Single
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
      Height          =   285
      Left            =   9180
      TabIndex        =   63
      Top             =   9240
      Width           =   1275
   End
End
Attribute VB_Name = "VendasAluguel_Consulta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private moCombo As cComboHelper
Private printSQL As String

Dim posX As Single

Dim cCfg As ConfigItem
Dim tipoEmpresa As Integer

Dim sSQL As String
Dim r As ADODB.Recordset
Dim totalRegistros As Long
Private Sub Limpar_Grid_Venda()
   Dim i As Integer

picAguarde.Visible = True
DoEvents
   With Grid
      .Clear
      .Cols = 8
      .rows = 2
      
      .ColWidth(0) = 150
      .ColWidth(1) = 800
      .ColWidth(2) = 1000
      .ColWidth(3) = 4300
      .ColWidth(4) = 1000
      .ColWidth(5) = 1100
      .ColWidth(6) = 1220
      .ColWidth(7) = 0
      
      .TextMatrix(0, 1) = "PEDIDO"
      .TextMatrix(0, 2) = "DATA"
      .TextMatrix(0, 3) = "NOME DO CLIENTE"
      .TextMatrix(0, 4) = "VALOR"
      .TextMatrix(0, 5) = "FORMA"
      .TextMatrix(0, 6) = "TIPO"
      .TextMatrix(0, 7) = "TIPO"
      .Redraw = False
      
      'colocar os cabeçalho em negrito
      For i = 0 To .Cols - 1
         .Col = i
         .Row = 0
         .CellFontBold = True
      Next i
      
      .ColAlignment(1) = 3
      .ColAlignment(2) = 3
      i = 1
      
      'MUDAR COR DE FONTE DA COLUNA
      For i = 1 To .rows - 1
         .Row = i
         .Col = 1
         .CellForeColor = &HC0&
         .CellFontBold = True
      Next
      
      'MUDAR COR DE FONTE DA COLUNA
      For i = 1 To .rows - 1
         .Row = i
         .Col = 4
         .CellForeColor = &H8000&
         .CellFontBold = True
      Next
      
      .rows = .rows - 1
      Grid.Redraw = True
   End With
   
   lblQtda.Caption = Format(0, ocMONEY)
   lblSubtotal.Caption = Format(0, ocMONEY)
   lblTotalProdutos.Caption = Format(0, ocMONEY)
   lblTotalServicos.Caption = Format(0, ocMONEY)
   lblTotalDesc.Caption = Format(0, ocMONEY)
   lblTotalAcresc.Caption = Format(0, ocMONEY)
   lblSubtotalBruto.Caption = Format(0, ocMONEY)
   lblTotalBalcao.Caption = Format(0, ocMONEY)
   lblTotalOficina.Caption = Format(0, ocMONEY)
   lblTotalAluguel.Caption = Format(0, ocMONEY)
picAguarde.Visible = False
End Sub

Private Sub LimparObjetos_Consulta()
cboMes.Text = ""
cboAno.Text = ""
cboVendedor.Text = ""
txtCodigo.Text = ""
cboCliente.Text = ""
mskFim.Mask = ""
mskFim.Text = ""
mskInicio.Mask = ""
mskInicio.Text = ""
txtCodFunc.Text = ""
txtCodCliente.Text = ""
End Sub

Private Sub PreencherPrincipal()
cboCriterioPrinc.Clear

'cboCriterioPrinc.AddItem "TODOS"
cboCriterioPrinc.AddItem "VENDEDOR"
cboCriterioPrinc.AddItem "CLIENTE"
cboCriterioPrinc.AddItem "PERIODO"
cboCriterioPrinc.AddItem "CÓDIGO"
cboCriterioPrinc.AddItem "MENSAL"
End Sub

Private Sub PreencherIndice()
cboIndice.Clear
cboIndice.AddItem "PEDIDO"
cboIndice.AddItem "DATA"
cboIndice.AddItem "POR NOME"
cboIndice.AddItem "FORMA PGTO"
cboIndice.AddItem "VALOR"
End Sub

Private Sub PreencherFormaPgto()
cboFormaPgto.Clear
cboFormaPgto.AddItem "À VISTA"
cboFormaPgto.AddItem "À PRAZO"
cboFormaPgto.AddItem "TODOS"
End Sub

Private Sub PreencherTipoConsulta()
cboTipo.Clear
cboTipo.AddItem "TODOS"
cboTipo.AddItem "BALCÃO"
cboTipo.AddItem "OFICINA"
cboTipo.AddItem "ALUGUEL"
End Sub


Private Sub cboAno_GotFocus()
Dim iAno As Integer, FirstYear As Integer, LastYear As Integer
Dim i As Integer

cboAno.Clear

iAno = Year(Date)
FirstYear = iAno - 2
LastYear = iAno + 2

For i = FirstYear To LastYear
   cboAno.AddItem i
Next

moCombo.AttachTo cboAno
End Sub

Private Sub cboAno_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then cmdLocalizar_Click
End Sub

Private Sub cboCliente_Click()
   On Error GoTo TrataErro
   
   If cboCliente.Text = "" Then txtCodCliente.Text = "": Exit Sub
   If cboCliente.ListIndex = -1 Then txtCodCliente.Text = "": Exit Sub
   txtCodCliente = cboCliente.ItemData(cboCliente.ListIndex)
   
TrataErro:
   If Err.Number = 381 Then Exit Sub
End Sub

Private Sub CboCliente_GotFocus()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   cboCliente.Clear
   
   sSQL = "SELECT * FROM cliente ORDER BY nome;"
   Set r = dbData.OpenRecordset(sSQL)
   
   Do While Not r.EOF
      cboCliente.AddItem r("nome")
      cboCliente.ItemData(cboCliente.NewIndex) = r("codigo")
      r.MoveNext
   Loop
   
   If r.State <> 0 Then r.Close
   Set r = Nothing
   
   moCombo.AttachTo cboCliente
End Sub

Private Sub CboCliente_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then cmdLocalizar_Click
End Sub

Private Sub CboCliente_LostFocus()
   cboCliente_Click
End Sub

Private Sub cboCriterioPrinc_Change()
   LimparObjetos_Consulta
   
If cboCriterioPrinc.Text = "CLIENTE" Then cboCriterioSec.Text = "TODOS"
If cboCriterioPrinc.Text = "VENDEDOR" Then cboCriterioSec.Text = "TODOS"
If cboCriterioPrinc.Text = "MECÂNICO" Then cboCriterioSec.Text = "TODOS"
   
   'If cboCriterioPrinc.Text = "TODOS" Then
      'lblVendedor.Visible = False
      'cboVendedor.Visible = False
      
      'lblInicio.Visible = False
      'mskInicio.Visible = False
      'lblFim.Visible = False
      'mskFim.Visible = False
      'lblAte.Visible = False
      'cmdCalendario1.Visible = False
      'cmdCalendario2.Visible = False
      
      'lblClientes.Visible = False
      'cboCliente.Visible = False
      
      'lblCodigo.Visible = False
      'txtCodigo.Visible = False
      
      'lblMes.Visible = False
      'cboMes.Visible = False
      'lblAno.Visible = False
      'cboAno.Visible = False
      
      'cboCriterioSec.Visible = False
      'lblSubConsulta.Visible = False
      'cmdLocalizar.Top = 180
      'cmdImprimir.Top = 180

      
   If cboCriterioPrinc.Text = "VENDEDOR" And cboCriterioSec.Text = "TODOS" Then
      lblVendedor.Caption = "Vendedor(a):"
      lblVendedor.Visible = True
      cboVendedor.Visible = True
      
      lblInicio.Visible = False
      mskInicio.Visible = False
      lblFim.Visible = False
      mskFim.Visible = False
      lblAte.Visible = False
      cmdCalendario1.Visible = False
      cmdCalendario2.Visible = False
      
      lblClientes.Visible = False
      cboCliente.Visible = False
      
      lblCodigo.Visible = False
      txtCodigo.Visible = False
      
      lblMes.Visible = False
      cboMes.Visible = False
      lblAno.Visible = False
      cboAno.Visible = False
      
      cboCriterioSec.Enabled = True
      lblSubConsulta.Enabled = True
      
    lblVendedor.Top = 180
    cboVendedor.Top = 420
    cmdLocalizar.Top = 420
    cmdLocalizar.Left = 5220
    'cmdImprimir.Top = 840

      cboVendedor.SetFocus
      
   ElseIf cboCriterioPrinc.Text = "CLIENTE" And cboCriterioSec.Text = "TODOS" Then
      lblVendedor.Visible = False
      cboVendedor.Visible = False
      
      lblInicio.Visible = False
      mskInicio.Visible = False
      lblFim.Visible = False
      mskFim.Visible = False
      lblAte.Visible = False
      cmdCalendario2.Visible = False
      cmdCalendario1.Visible = False
      
      lblClientes.Visible = True
      cboCliente.Visible = True
      
      lblCodigo.Visible = False
      txtCodigo.Visible = False
      
      lblMes.Visible = False
      cboMes.Visible = False
      lblAno.Visible = False
      cboAno.Visible = False
      
      cboCriterioSec.Enabled = True
      lblSubConsulta.Enabled = True
    lblClientes.Top = 180
    cboCliente.Top = 420
    cmdLocalizar.Top = 420
    cmdLocalizar.Left = 5220
    'cmdImprimir.Top = 840
      
      cboCliente.SetFocus
      
   ElseIf cboCriterioPrinc.Text = "PERIODO" Then
      lblVendedor.Visible = False
      cboVendedor.Visible = False
      
      lblInicio.Visible = True
      mskInicio.Visible = True
      lblFim.Visible = True
      mskFim.Visible = True
      lblAte.Visible = True
      cmdCalendario1.Visible = True
      cmdCalendario2.Visible = True
      
      lblClientes.Visible = False
      cboCliente.Visible = False
      
      lblCodigo.Visible = False
      txtCodigo.Visible = False
    cmdCal1.Visible = False
    mskData.Visible = False
    lblData.Visible = False
      
      lblMes.Visible = False
      cboMes.Visible = False
      lblAno.Visible = False
      cboAno.Visible = False
      
      cboCriterioSec.Enabled = False
      lblSubConsulta.Enabled = False
    lblInicio.Top = 180
    lblFim.Top = 180
    mskInicio.Top = 420
    mskFim.Top = 420
    lblAte.Top = 420
    cmdCalendario1.Top = 420
    cmdCalendario2.Top = 420
    cmdLocalizar.Top = 420
    cmdLocalizar.Left = 2880
    'cmdImprimir.Top = 840
      
      mskInicio.SetFocus
      
   ElseIf cboCriterioPrinc.Text = "CÓDIGO" Then
      lblVendedor.Visible = False
      cboVendedor.Visible = False
      
      lblInicio.Visible = False
      mskInicio.Visible = False
      lblFim.Visible = False
      mskFim.Visible = False
      lblAte.Visible = False
      cmdCalendario1.Visible = False
      cmdCalendario2.Visible = False
      
      lblClientes.Visible = False
      cboCliente.Visible = False
      
      lblCodigo.Visible = True
      txtCodigo.Visible = True
      
      lblMes.Visible = False
      cboMes.Visible = False
      lblAno.Visible = False
      cboAno.Visible = False

    cmdCal1.Visible = False
    mskData.Visible = False
    lblData.Visible = False
      
      cboCriterioSec.Enabled = False
      lblSubConsulta.Enabled = False
    lblCodigo.Top = 180
    txtCodigo.Top = 420
    cmdLocalizar.Top = 420
    cmdLocalizar.Left = 1600
    'cmdImprimir.Top = 840
      
      txtCodigo.SetFocus
      
   ElseIf cboCriterioPrinc.Text = "MENSAL" Then
      lblVendedor.Visible = False
      cboVendedor.Visible = False
      
      lblInicio.Visible = False
      mskInicio.Visible = False
      lblFim.Visible = False
      mskFim.Visible = False
      lblAte.Visible = False
      cmdCalendario1.Visible = False
      cmdCalendario2.Visible = False
    cmdCal1.Visible = False
    mskData.Visible = False
    lblData.Visible = False
      
      lblClientes.Visible = False
      cboCliente.Visible = False
      
      lblCodigo.Visible = False
      txtCodigo.Visible = False
      
      lblMes.Visible = True
      cboMes.Visible = True
      lblAno.Visible = True
      cboAno.Visible = True
      
      cboCriterioSec.Enabled = False
      lblSubConsulta.Enabled = False
    lblMes.Top = 180
    lblAno.Top = 180
    cboMes.Top = 420
    cboAno.Top = 420
    cmdCalendario1.Top = 420
    cmdLocalizar.Top = 420
    cmdLocalizar.Left = 2880
    'cmdImprimir.Top = 840
      
      If cboMes.Visible = True Then cboMes.SetFocus
   ElseIf cboCriterioPrinc.Text = "MECÂNICO" And cboCriterioSec.Text = "TODOS" Then
      lblVendedor.Caption = "MecÂnico:"
      lblVendedor.Visible = True
      cboVendedor.Visible = True
      
      lblInicio.Visible = False
      mskInicio.Visible = False
      lblFim.Visible = False
      mskFim.Visible = False
      lblAte.Visible = False
      cmdCalendario1.Visible = False
      cmdCalendario2.Visible = False
    cmdCal1.Visible = False
    mskData.Visible = False
    lblData.Visible = False
      
      lblClientes.Visible = False
      cboCliente.Visible = False
      
      lblCodigo.Visible = False
      txtCodigo.Visible = False
      
      lblMes.Visible = False
      cboMes.Visible = False
      lblAno.Visible = False
      cboAno.Visible = False
      
      cboCriterioSec.Enabled = True
      lblSubConsulta.Enabled = True
    lblVendedor.Top = 180
    cboVendedor.Top = 420
    cmdLocalizar.Top = 420
    cmdLocalizar.Left = 5220
      
      cboVendedor.SetFocus
   Else
      Exit Sub
   End If
   
   'cboCriterioSec.Clear
   'cboIndice.Clear
   'cboFormaPgto.Clear
   'cboTipoPgto.Clear
   'CboFormaPgtoSec.Clear
   'cboTipoPgtoSec.Clear
  
   If cboCriterioPrinc.Text = "VENDEDOR" Or cboCriterioPrinc.Text = "CLIENTE" Or cboCriterioPrinc.Text = "MECÂNICO" Then
      cboCriterioSec.Text = "TODOS"
   Else
      cboCriterioSec.Text = ""
   End If
End Sub

Private Sub cboCriterioPrinc_Click()
   cboCriterioPrinc_Change
End Sub

Private Sub cboCriterioPrinc_GotFocus()
moCombo.AttachTo cboCriterioPrinc
End Sub

Private Sub cboCriterioPrinc_Validate(Cancel As Boolean)
If cboCriterioSec.Text = "TODOS" Then
   lblMes.Visible = False
   cboMes.Visible = False
   lblAno.Visible = False
   cboAno.Visible = False
   cmdCal1.Visible = False
   mskData.Visible = False
   lblData.Visible = False
End If

If cboCriterioSec.Text = "MENSAL" Then
   lblMes.Visible = True
   cboMes.Visible = True
   lblAno.Visible = True
   cboAno.Visible = True
   cmdCal1.Visible = False
   mskData.Visible = False
   lblData.Visible = False
End If

If cboCriterioSec.Text = "DATA" Then
   lblMes.Visible = False
   cboMes.Visible = False
   lblAno.Visible = False
   cboAno.Visible = False
   cmdCal1.Visible = True
   mskData.Visible = True
   lblData.Visible = True
End If
End Sub

Private Sub cboCriterioSec_Change()

'If cboCriterioPrinc.Text = "CLIENTE" Then cboCriterioSec.Text = "TODOS"
'If cboCriterioPrinc.Text = "VENDEDOR" Then cboCriterioSec.Text = "TODOS"

If cboCriterioSec.Text = "TODOS" Then
   lblMes.Visible = False
   cboMes.Visible = False
   lblAno.Visible = False
   cboAno.Visible = False
   cmdCal1.Visible = False
   mskData.Visible = False
   lblData.Visible = False
    cmdLocalizar.Top = 420
    cmdLocalizar.Left = 5220
End If

If cboCriterioSec.Text = "MENSAL" Then
   lblMes.Visible = True
   cboMes.Visible = True
   lblAno.Visible = True
   cboAno.Visible = True
   cmdCal1.Visible = False
   mskData.Visible = False
   lblData.Visible = False
   
    lblMes.Top = 780
    lblAno.Top = 780
    cboMes.Top = 1020
    cboAno.Top = 1020
    cmdLocalizar.Top = 420
    cmdLocalizar.Left = 5220
End If

If cboCriterioSec.Text = "DATA" Then
   lblMes.Visible = False
   cboMes.Visible = False
   lblAno.Visible = False
   cboAno.Visible = False
   cmdCal1.Visible = True
   mskData.Visible = True
   lblData.Visible = True
    lblData.Top = 780
    mskData.Top = 1020
    cmdCal1.Top = 1020
    cmdLocalizar.Top = 420
    cmdLocalizar.Left = 5220
End If

End Sub

Private Sub cboCriterioSec_Click()
   cboCriterioSec_Change
End Sub

Private Sub cboCriterioSec_GotFocus()
cboCriterioSec.Clear

If cboCriterioPrinc.Text = "CLIENTE" Then
   cboCriterioSec.AddItem "TODOS"
   cboCriterioSec.AddItem "MENSAL"
ElseIf cboCriterioSec.Enabled Then
   cboCriterioSec.AddItem "TODOS"
   cboCriterioSec.AddItem "MENSAL"
   cboCriterioSec.AddItem "DATA"
End If

moCombo.AttachTo cboCriterioSec
End Sub

Private Sub cboCriterioSec_LostFocus()
   If cboCriterioSec.Text = "" Then cboCriterioSec.Text = "TODOS"
End Sub


Private Sub cboFormaPgto_LostFocus()
'PreencherTipoPgto
End Sub


Private Sub cboIndice_GotFocus()
moCombo.AttachTo cboIndice
End Sub

Private Sub cboMes_GotFocus()
cboMes.Clear

cboMes.AddItem "Janeiro"
cboMes.AddItem "Fevereiro"
cboMes.AddItem "Março"
cboMes.AddItem "Abril"
cboMes.AddItem "Maio"
cboMes.AddItem "Junho"
cboMes.AddItem "Julho"
cboMes.AddItem "Agosto"
cboMes.AddItem "Setembro"
cboMes.AddItem "Outubro"
cboMes.AddItem "Novembro"
cboMes.AddItem "Dezembro"

moCombo.AttachTo cboMes
End Sub

Private Sub cboMes_LostFocus()
   cboAno.SetFocus
End Sub







Private Sub cboVendedor_Click()
   cboVendedor_LostFocus
End Sub

Private Sub cboVendedor_GotFocus()
   Dim sSQL As String
   Dim r As ADODB.Recordset
   
   cboVendedor.Clear
   
   sSQL = "SELECT codigo, nome, cargo FROM funcionario ORDER BY nome;"
   Set r = dbData.OpenRecordset(sSQL)
   
   Do While Not r.EOF
      cboVendedor.AddItem r("nome")
      cboVendedor.ItemData(cboVendedor.NewIndex) = r("codigo")
      r.MoveNext
   Loop
   
   If r.State <> 0 Then r.Close
   Set r = Nothing
   
   moCombo.AttachTo cboVendedor
End Sub

Private Sub cboVendedor_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then cmdLocalizar_Click
End Sub

Private Sub cboVendedor_LostFocus()
   On Error GoTo TrataErro
   
   If cboVendedor.Text = "" Then txtCodFunc.Text = "": Exit Sub
   If cboVendedor.ListIndex = -1 Then txtCodFunc.Text = "": Exit Sub
   txtCodFunc = cboVendedor.ItemData(cboVendedor.ListIndex)
   
TrataErro:
   If Err.Number = 381 Then Exit Sub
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

mskData = Format(varData, "dd/mm/yyyy")   'Exibe a data no campo
End Sub
Private Sub cmdCalendario1_Click()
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

Private Sub cmdCalendario2_Click()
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
  
   mskFim = Format(varData, "dd/mm/yy")   'Exibe a data no campo
End Sub


Private Sub cmdExibirParcelas_Click()
If Grid.Col = 0 Then Exit Sub
   If IsNumeric(Grid.TextMatrix(Grid.Row, 1)) = True Then
         Vendas_Consulta_Geral_Parcelas.loadInformacoes (Grid.TextMatrix(Grid.Row, 1))
         Vendas_Consulta_Geral_Parcelas.Show 1
   End If
End Sub

Private Sub cmdExibirProdutos_Click()
If Grid.Col = 0 Then Exit Sub
If IsNumeric(Grid.TextMatrix(Grid.Row, 1)) = True Then
   If Grid.Col = 1 Then
      If Grid.TextMatrix(Grid.Row, 1) = "" Then Exit Sub
      Parcelas_Consulta_Produtos.loadPedidos Grid.TextMatrix(Grid.Row, 1), Grid.TextMatrix(Grid.Row, 3)
      Parcelas_Consulta_Produtos.Show 1
   End If
End If
End Sub

Private Sub cmdImprimir_Click()
Dim r As ADODB.Recordset

'colocar o nome da maquina na barra de status
Dim var_Impressora As String
Dim oIni As ini

Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"
var_Impressora = oIni.LerTexto("DADOS_IMPRESSORA", "impressora")
Set oIni = Nothing

Me.Hide

Set r = dbData.OpenRecordset(printSQL)

'If cboTipo.Text = "VENDA" Or cboTipo.Text = "ORÇAMENTOS" Or cboTipo.Text = "OFICINA" Then
   Set REL_Cons_Venda.Relatorio.Recordset = r
   
   REL_Cons_Venda.dfQuant.Caption = lblQtda.Caption
   REL_Cons_Venda.dfSubtotal.Caption = lblSubtotal.Caption
   REL_Cons_Venda.dfDesconto.Caption = lblTotalDesc.Caption
   REL_Cons_Venda.dfAcrescimo.Caption = lblTotalAcresc.Caption
   REL_Cons_Venda.dfSubtotalBruto.Caption = lblSubtotalBruto.Caption
   REL_Cons_Venda.dfProdutos.Caption = lblTotalProdutos.Caption
   REL_Cons_Venda.dfServicos.Caption = lblTotalServicos.Caption
   REL_Cons_Venda.dfBalcao.Caption = lblTotalBalcao.Caption
   REL_Cons_Venda.dfOficina.Caption = lblTotalOficina.Caption
   REL_Cons_Venda.dfTotal.Caption = lblSubtotalBruto.Caption
   
   'REL_Cons_Venda.dfDesc.Caption = lblDesc.Caption
   'REL_Cons_Venda.dfAcresc.Caption = lblAcresc.Caption

   'If cboTipo.Text = "VENDA" Then
      REL_Cons_Venda.lblTitulo.Caption = "CONSULTA DE VENDAS E ALUGUÉIS"
   'ElseIf cboTipo.Text = "ORÇAMENTOS" Then
   '   REL_Cons_Venda.lblTitulo.Caption = "RELATÓRIO DE ORÇAMENTOS"
   'End If

   If cboFormaPgto.Text = "TODOS" Then
      REL_Cons_Venda.rfForma.Caption = "TODAS"
   ElseIf cboFormaPgto.Text = "À VISTA" Then
      REL_Cons_Venda.rfForma.Caption = "À VISTA"
   ElseIf cboFormaPgto.Text = "À PRAZO" Then
      REL_Cons_Venda.rfForma.Caption = "À PRAZO"
   Else
      REL_Cons_Venda.rfForma.Caption = "TODAS"
   End If

   'If cboTipoPgto.Text = "TODOS" Then
   '   REL_Cons_Venda.rfTipo.Caption = "TODAS"
   'ElseIf cboTipoPgto.Text = "AVULSO" Then
   '   REL_Cons_Venda.rfTipo.Caption = "AVULSO"
   'ElseIf cboTipoPgto.Text = "DINHEIRO" Then
   '   REL_Cons_Venda.rfTipo.Caption = "DINHEIRO"
   'ElseIf cboTipoPgto.Text = "CARTÃO" Then
   '   REL_Cons_Venda.rfTipo.Caption = "CARTÃO"
   'ElseIf cboTipoPgto.Text = "CHEQUE" Then
   '   REL_Cons_Venda.rfTipo.Caption = "CHEQUE"
   'ElseIf cboTipoPgto.Text = "PROMISSORIA" Then
   '   REL_Cons_Venda.rfTipo.Caption = "PROMISSÓRIA"
   'ElseIf cboTipoPgto.Text = "PIX" Then
   '   REL_Cons_Venda.rfTipo.Caption = "PIX"
   'Else
   '   REL_Cons_Venda.rfTipo.Caption = "TODAS"
   'End If

   If cboCriterioPrinc.Text = "VENDEDOR" Then
      REL_Cons_Venda.rfCons1.Caption = "Vendedor = " & cboVendedor.Text & ""
   ElseIf cboCriterioPrinc.Text = "CLIENTE" Then
      REL_Cons_Venda.rfCons1.Caption = "Cliente = " & cboCliente.Text & ""
   ElseIf cboCriterioPrinc.Text = "PERIODO" Then
      REL_Cons_Venda.rfCons1.Caption = "Intervalo de " & mskInicio.Text & " à " & mskFim.Text
   ElseIf cboCriterioPrinc.Text = "CÓDIGO" Then
      REL_Cons_Venda.rfCons1.Caption = "Código = " & txtCodigo.Text & ""
   ElseIf cboCriterioPrinc.Text = "MENSAL" Then
      REL_Cons_Venda.rfCons1.Caption = "Mês/Ano = " & cboMes.Text & "/" & cboAno.Text
   ElseIf cboCriterioPrinc.Text = "TODOS" Then
      REL_Cons_Venda.rfCons1.Caption = "TODOS"
   ElseIf cboCriterioSec.Enabled Then
      REL_Cons_Venda.rfCons1.Caption = cboCriterioPrinc.Text & " = " & cboVendedor.Text
   Else
      REL_Cons_Venda.rfCons1.Caption = "TODOS"
   End If

   If cboCriterioSec.Text = "MENSAL" Then
      REL_Cons_Venda.rfCons2.Caption = "Mês/Ano = " & cboMes.Text & "/" & cboAno.Text
   End If
   
   REL_Cons_Venda.Relatorio.Ativar
   Unload REL_Cons_Venda

'End If

Me.Show 1
End Sub

Public Sub cmdLocalizar_Click()
totalRegistros = "0"
Dim vTABELAS As String
Dim SQLCount As String
Dim SQLWhere As String
Dim vWhere As String
Dim vPegarCliente As String

'INDICE
Dim INDICE As String
If cboIndice.Text = "DATA" Then
   INDICE = "data_compra;"
ElseIf cboIndice.Text = "POR NOME" Then
   INDICE = "nome;"
ElseIf cboIndice.Text = "FORMA PGTO" Then
   INDICE = "tipo_pagamento;"
ElseIf cboIndice.Text = "VALOR" Then
   INDICE = "pedidos_1.total;"
ElseIf cboIndice.Text = "PEDIDO" Then
   INDICE = "pedidos_1.cod_pedido;"
Else
   INDICE = "pedidos_1.cod_pedido;"
End If

'FORMA DE PAGAMENTO ============= ver depois
Dim TipoPgto As String

If cboFormaPgto.Text = "À VISTA" Then
   TipoPgto = " AND (pedidos_1.tipo_pagamento = 'À Vista')"
ElseIf cboFormaPgto.Text = "À PRAZO" Then
   TipoPgto = " AND (pedidos_1.tipo_pagamento = 'À prazo')"
Else
    TipoPgto = " AND (pedidos_1.tipo_pagamento IN ('À Vista', 'À prazo'))"
End If

'TIPO DE PAGAMENTO (PARCELAS)
Dim vTipoPgtoParcelas As String
'If cboFormaPgto.Text = "À VISTA" Then
'    If cboTipoPgto.Text = "TODOS" Then
'    ElseIf cboTipoPgto.Text = "DINHEIRO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'DINHEIRO')"
'    ElseIf cboTipoPgto.Text = "CARTÃO DÉBITO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'CARTAO') and (parcelas.TIPO_CARTAO = 'D')"""
'    ElseIf cboTipoPgto.Text = "CARTÃO CRÉDITO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'CARTAO') and (parcelas.TIPO_CARTAO = 'C')"""
'    ElseIf cboTipoPgto.Text = "TRANSFERÊNCIA" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'TRANSFERENCIA')"
'    ElseIf cboTipoPgto.Text = "DEPOSITO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'DEPOSITO')"
'    ElseIf cboTipoPgto.Text = "FINANCEIRA" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'FINANCEIRA')"
'    ElseIf cboTipoPgto.Text = "PROMISSÓRIA" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'PROMISSORIA')"
'    ElseIf cboTipoPgto.Text = "CHEQUE" Then
 '       vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'CHEQUE')"
 '   ElseIf cboTipoPgto.Text = "BOLETO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'BOLETO')"
'    ElseIf cboTipoPgto.Text = "PIX" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'PIX')"
'    End If
'ElseIf cboFormaPgto.Text = "À PRAZO" Then
'    If cboTipoPgto.Text = "TODOS" Then
'    ElseIf cboTipoPgto.Text = "DINHEIRO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'DINHEIRO')"
'    ElseIf cboTipoPgto.Text = "CARTÃO DÉBITO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'CARTAO') and (parcelas.TIPO_CARTAO = 'D')"""
'    ElseIf cboTipoPgto.Text = "CARTÃO CRÉDITO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'CARTAO') and (parcelas.TIPO_CARTAO = 'C')"""
'    ElseIf cboTipoPgto.Text = "TRANSFERÊNCIA" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'TRANSFERENCIA')"
'    ElseIf cboTipoPgto.Text = "DEPOSITO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'DEPOSITO')"
'    ElseIf cboTipoPgto.Text = "FINANCEIRA" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'FINANCEIRA')"
'    ElseIf cboTipoPgto.Text = "PROMISSÓRIA" Then
 '       vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'PROMISSORIA')"
'    ElseIf cboTipoPgto.Text = "CHEQUE" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'CHEQUE')"
'    ElseIf cboTipoPgto.Text = "BOLETO" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'BOLETO')"
'    ElseIf cboTipoPgto.Text = "PIX" Then
'        vTipoPgtoParcelas = " AND (parcelas.FORMA_PGTO = 'PIX')"
'    End If
'Else
'End If

If cboFormaPgto.Text = "À PRAZO" Then
    'If cboTipoPgto.Text = "TODOS" Then
    '   vTipoPgtoParcelas = ""
    'ElseIf cboTipoPgto.Text = "DINHEIRO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'DINHEIRO')"
    'ElseIf cboTipoPgto.Text = "CARTÃO DÉBITO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'CARTAO') and (parcelas.TIPO_CARTAO = 'D')"
    'ElseIf cboTipoPgto.Text = "CARTÃO CRÉDITO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'CARTAO') and (parcelas.TIPO_CARTAO = 'C')"
    'ElseIf cboTipoPgto.Text = "TRANSFERÊNCIA" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'TRANSFERENCIA')"
    'ElseIf cboTipoPgto.Text = "DEPOSITO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'DEPOSITO')"
    'ElseIf cboTipoPgto.Text = "FINANCEIRA" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'FINANCEIRA')"
    'ElseIf cboTipoPgto.Text = "PROMISSÓRIA" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'PROMISSORIA')"
    'ElseIf cboTipoPgto.Text = "CHEQUE" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'Cheque')"
    'ElseIf cboTipoPgto.Text = "BOLETO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'BOLETO')"
    'ElseIf cboTipoPgto.Text = "PIX" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) = 'PIX')"
    'Else
    '    vTipoPgtoParcelas = ""
    'End If
ElseIf cboFormaPgto.Text = "À VISTA" Then
    'If cboTipoPgto.Text = "TODOS" Then
    '   vTipoPgtoParcelas = ""
    'ElseIf cboTipoPgto.Text = "DINHEIRO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'DINHEIRO')"
    'ElseIf cboTipoPgto.Text = "CARTÃO DÉBITO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'CARTAO') and (parcelas.TIPO_CARTAO = 'D')"
    'ElseIf cboTipoPgto.Text = "CARTÃO CRÉDITO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'CARTAO') and (parcelas.TIPO_CARTAO = 'C')"
    'ElseIf cboTipoPgto.Text = "TRANSFERÊNCIA" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'TRANSFERENCIA')"
    'ElseIf cboTipoPgto.Text = "DEPOSITO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'DEPOSITO')"
    'ElseIf cboTipoPgto.Text = "FINANCEIRA" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'FINANCEIRA')"
    'ElseIf cboTipoPgto.Text = "PROMISSÓRIA" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'PROMISSORIA')"
    'ElseIf cboTipoPgto.Text = "CHEQUE" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'Cheque')"
    'ElseIf cboTipoPgto.Text = "BOLETO" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'BOLETO')"
    'ElseIf cboTipoPgto.Text = "PIX" Then
    '   vTipoPgtoParcelas = " AND ((CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Vista' THEN parcelas.FORMA_PGTO else pedidos_1.PAGAMENTO END) = 'PIX')"
    'Else
    '    vTipoPgtoParcelas = ""
    'End If
Else
End If

Dim varTipoConsulta As String
varTipoConsulta = "IN ('VENDA', 'OFICINA', 'ALUGUEL')"


'consulta principal
'sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, parcelas.FORMA_PGTO as pFormaPgto, parcelas.VALOR_FINAL as pValorPgto, parcelas.TIPO_CARTAO, " & _
       "(CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) AS vTipoPgto, "
 

'vTABELAS = " FROM pedidos AS pedidos_1 INNER JOIN parcelas ON pedidos_1.COD_PEDIDO = parcelas.COD_PEDIDO"

If cboCriterioPrinc.Text = "" Then Exit Sub
   
   'VENDEDOR - TODOS
    If cboCriterioPrinc.Text = "VENDEDOR" And cboCriterioSec.Text = "TODOS" Then
        If cboVendedor.Text = "" Then Limpar_Grid_Venda: Exit Sub
      
        'sSQL = sSQL & vTABELAS & " Where (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        'SQLWhere = " Where (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "

        sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE,  " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"
            
        

        'sSQL = "SELECT DISTINCT COD_PEDIDO AS var_codped, DATA_COMPRA, SUBTOTAL, ValorAcrescReal, ValorDescReal, TOTAL AS var_total, TIPO_PAGAMENTO, PAGAMENTO, TIPO_PEDIDO, COD_CLIENTE, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"
        
   'VENDEDOR - MENSAL
    ElseIf cboCriterioPrinc.Text = "VENDEDOR" And cboCriterioSec.Text = "MENSAL" Then
        If cboVendedor.Text = "" Then Limpar_Grid_Venda: Exit Sub
        If cboMes.Text = "" Or cboAno.Text = "" Then Limpar_Grid_Venda: Exit Sub
      
        'sSQL = sSQL & vTABELAS & " Where (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (Month(pedidos_1.data_compra) = " & cboMES.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        'SQLWhere = " Where (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (Month(pedidos_1.data_compra) = " & cboMES.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "

        'sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, parcelas.FORMA_PGTO AS pFormaPgto, parcelas.VALOR_FINAL AS pValorPgto, parcelas.TIPO_CARTAO, " & _
            "(CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) AS vTipoPgto, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 INNER JOIN  parcelas ON pedidos_1.COD_PEDIDO = parcelas.COD_PEDIDO " & _
            "WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"
            
        sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE,  " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"

   'VENDEDOR - DATA
    ElseIf cboCriterioPrinc.Text = "VENDEDOR" And cboCriterioSec.Text = "DATA" Then
        If cboVendedor.Text = "" Then Limpar_Grid_Venda: Exit Sub
        If mskData.Text = "" Then Exit Sub

        'sSQL = sSQL & vTABELAS & " Where (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.data_compra = CONVERT(DATETIME, '" & Format(mskData, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        'SQLWhere = " Where (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.data_compra = CONVERT(DATETIME, '" & Format(mskData, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "

        'sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, parcelas.FORMA_PGTO AS pFormaPgto, parcelas.VALOR_FINAL AS pValorPgto, parcelas.TIPO_CARTAO, " & _
            "(CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) AS vTipoPgto, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.data_compra = CONVERT(DATETIME, '" & Format(mskData, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 INNER JOIN  parcelas ON pedidos_1.COD_PEDIDO = parcelas.COD_PEDIDO " & _
            "WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.data_compra = CONVERT(DATETIME, '" & Format(mskData, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"
        sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE,  " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (pedidos_1.cod_funcionario = " & txtCodFunc.Text & ") AND (pedidos_1.data_compra = CONVERT(DATETIME, '" & Format(mskData, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"

   'MECÂNICO - TODOS
    ElseIf cboCriterioPrinc.Text = "MECÂNICO" And cboCriterioSec.Text = "TODOS" Then
        If Not TemTabelasOS(True) Then Limpar_Grid_Venda: Exit Sub
        If cboVendedor.Text = "" Then Limpar_Grid_Venda: Exit Sub

        sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE,  " & _
            "(SELECT DISTINCT cliente.Nome FROM cliente WHERE cliente.CODIGO = pedidos_1.COD_CLIENTE) AS Nome " & _
            "FROM pedidos AS pedidos_1 INNER JOIN OS ON OS.COD_PEDIDO = pedidos_1.COD_PEDIDO " & _
            "WHERE (OS.COD_RESPONSAVEL = " & txtCodFunc.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"

   'MECÂNICO - MENSAL
    ElseIf cboCriterioPrinc.Text = "MECÂNICO" And cboCriterioSec.Text = "MENSAL" Then
        If Not TemTabelasOS(True) Then Limpar_Grid_Venda: Exit Sub
        If cboVendedor.Text = "" Then Limpar_Grid_Venda: Exit Sub
        If cboMes.Text = "" Or cboAno.Text = "" Then Limpar_Grid_Venda: Exit Sub

        sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE,  " & _
            "(SELECT DISTINCT cliente.Nome FROM cliente WHERE cliente.CODIGO = pedidos_1.COD_CLIENTE) AS Nome " & _
            "FROM pedidos AS pedidos_1 INNER JOIN OS ON OS.COD_PEDIDO = pedidos_1.COD_PEDIDO " & _
            "WHERE (OS.COD_RESPONSAVEL = " & txtCodFunc.Text & ") AND (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"

   'MECÂNICO - DATA
    ElseIf cboCriterioPrinc.Text = "MECÂNICO" And cboCriterioSec.Text = "DATA" Then
        If Not TemTabelasOS(True) Then Limpar_Grid_Venda: Exit Sub
        If cboVendedor.Text = "" Then Limpar_Grid_Venda: Exit Sub
        If mskData.Text = "" Then Exit Sub

        sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE,  " & _
            "(SELECT DISTINCT cliente.Nome FROM cliente WHERE cliente.CODIGO = pedidos_1.COD_CLIENTE) AS Nome " & _
            "FROM pedidos AS pedidos_1 INNER JOIN OS ON OS.COD_PEDIDO = pedidos_1.COD_PEDIDO " & _
            "WHERE (OS.COD_RESPONSAVEL = " & txtCodFunc.Text & ") AND (pedidos_1.data_compra = CONVERT(DATETIME, '" & Format(mskData, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"

   'CLIENTE - TODOS
    ElseIf cboCriterioPrinc.Text = "CLIENTE" And cboCriterioSec.Text = "TODOS" Then
        If txtCodCliente.Text = "" Then Limpar_Grid_Venda: Exit Sub

        sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, cliente.nome " & _
                " "
        vTABELAS = " FROM pedidos as pedidos_1 INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO"

        sSQL = sSQL & vTABELAS & " Where (cliente.codigo = " & txtCodCliente.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") and cancelado = '0' " & TipoPgto & " "
        SQLWhere = " Where (cliente.codigo = " & txtCodCliente.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") and cancelado = '0' " & TipoPgto & " "

        'sSQL = "SELECT DISTINCT COD_PEDIDO AS var_codped, DATA_COMPRA, SUBTOTAL, ValorAcrescReal, ValorDescReal, TOTAL AS var_total, TIPO_PAGAMENTO, PAGAMENTO, TIPO_PEDIDO, COD_CLIENTE, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & vTipoPgtoParcelas & "      " & _
            "ORDER BY var_codped"

   'CLIENTE - MENSAL
    ElseIf cboCriterioPrinc.Text = "CLIENTE" And cboCriterioSec.Text = "MENSAL" Then
        If txtCodCliente.Text = "" Then Limpar_Grid_Venda: Exit Sub
        If cboMes.Text = "" Or cboAno.Text = "" Then Limpar_Grid_Venda: Exit Sub

        'sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, parcelas.FORMA_PGTO as pFormaPgto, parcelas.VALOR_FINAL as pValorPgto, parcelas.TIPO_CARTAO, cliente.nome, " & _
                "(CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) AS vTipoPgto "

        'vTABELAS = " FROM pedidos AS pedidos_1 INNER JOIN parcelas ON pedidos_1.COD_PEDIDO = parcelas.COD_PEDIDO INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO"

        'sSQL = sSQL & vTABELAS & " Where (cliente.codigo = " & txtCodCliente.Text & ") and (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        'SQLWhere = " Where (cliente.codigo = " & txtCodCliente.Text & ") and (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "

        sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, cliente.nome " & _
                " "
        vTABELAS = " FROM pedidos as pedidos_1 INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO"

        sSQL = sSQL & vTABELAS & " Where (cliente.codigo = " & txtCodCliente.Text & ") and (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") and cancelado = '0' " & TipoPgto & " "
        'SQLWhere = " Where (cliente.codigo = " & txtCodCliente.Text & ") and (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & TipoPgto & " "


   
   'PERIODO
    ElseIf cboCriterioPrinc.Text = "PERIODO" And cboCriterioSec.Text = "" Then
        If Not IsDate(mskInicio) Or Not IsDate(mskFim) Then Limpar_Grid_Venda: Exit Sub

        'sSQL = sSQL & vTABELAS & " Where (pedidos_1.data_compra >= CONVERT(DATETIME, '" & Format(mskInicio.Text, ocDATA) & "', 103)) AND (pedidos_1.data_compra <= CONVERT(DATETIME, '" & Format(mskFim.Text, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        'SQLWhere = " Where (pedidos_1.data_compra >= CONVERT(DATETIME, '" & Format(mskInicio.Text, ocDATA) & "', 103)) AND (pedidos_1.data_compra <= CONVERT(DATETIME, '" & Format(mskFim.Text, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        
        'sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, parcelas.FORMA_PGTO AS pFormaPgto, parcelas.VALOR_FINAL AS pValorPgto, parcelas.TIPO_CARTAO, " & _
            "(CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) AS vTipoPgto, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.data_compra >= CONVERT(DATETIME, '" & Format(mskInicio.Text, ocDATA) & "', 103)) AND (pedidos_1.data_compra <= CONVERT(DATETIME, '" & Format(mskFim.Text, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 INNER JOIN  parcelas ON pedidos_1.COD_PEDIDO = parcelas.COD_PEDIDO " & _
            "WHERE (pedidos_1.data_compra >= CONVERT(DATETIME, '" & Format(mskInicio.Text, ocDATA) & "', 103)) AND (pedidos_1.data_compra <= CONVERT(DATETIME, '" & Format(mskFim.Text, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"
        sSQL = "SELECT DISTINCT COD_PEDIDO AS var_codped, DATA_COMPRA, SUBTOTAL, ValorAcrescReal, ValorDescReal, TOTAL AS var_total, TIPO_PAGAMENTO, PAGAMENTO, TIPO_PEDIDO, COD_CLIENTE, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.data_compra >= CONVERT(DATETIME, '" & Format(mskInicio.Text, ocDATA) & "', 103)) AND (pedidos_1.data_compra <= CONVERT(DATETIME, '" & Format(mskFim.Text, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (pedidos_1.data_compra >= CONVERT(DATETIME, '" & Format(mskInicio.Text, ocDATA) & "', 103)) AND (pedidos_1.data_compra <= CONVERT(DATETIME, '" & Format(mskFim.Text, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"
            
        'sSQL = "SELECT DISTINCT COD_PEDIDO AS var_codped, DATA_COMPRA, SUBTOTAL, ValorAcrescReal, ValorDescReal, TOTAL AS var_total, TIPO_PAGAMENTO, PAGAMENTO, TIPO_PEDIDO, COD_CLIENTE, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.data_compra >= CONVERT(DATETIME, '" & Format(mskInicio.Text, ocDATA) & "', 103)) AND (pedidos_1.data_compra <= CONVERT(DATETIME, '" & Format(mskFim.Text, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (pedidos_1.data_compra >= CONVERT(DATETIME, '" & Format(mskInicio.Text, ocDATA) & "', 103)) AND (pedidos_1.data_compra <= CONVERT(DATETIME, '" & Format(mskFim.Text, ocDATA) & "', 103)) AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"
   'Debug.Print sSQL
   'CODIGO
    ElseIf cboCriterioPrinc.Text = "CÓDIGO" And cboCriterioSec.Text = "" Then
        If txtCodigo.Text = "" Then Limpar_Grid_Venda: Exit Sub
        
        'sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, parcelas.FORMA_PGTO as pFormaPgto, parcelas.VALOR_FINAL as pValorPgto, parcelas.TIPO_CARTAO, cliente.nome, " & _
        "(CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) AS vTipoPgto "

        'vTABELAS = " FROM pedidos AS pedidos_1 INNER JOIN parcelas ON pedidos_1.COD_PEDIDO = parcelas.COD_PEDIDO INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO"

        'sSQL = sSQL & vTABELAS & " Where (pedidos_1.cod_pedido = " & txtCodigo.Text & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        'SQLWhere = " Where (pedidos_1.cod_pedido = " & txtCodigo.Text & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        
        sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, cliente.nome " & _
                " "
        vTABELAS = " FROM pedidos as pedidos_1 INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO"

        sSQL = sSQL & vTABELAS & " Where (pedidos_1.cod_pedido = " & txtCodigo.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") and cancelado = '0' " & TipoPgto & " "
        
               sSQL = "SELECT DISTINCT COD_PEDIDO AS var_codped, DATA_COMPRA, SUBTOTAL, ValorAcrescReal, ValorDescReal, TOTAL AS var_total, TIPO_PAGAMENTO, PAGAMENTO, TIPO_PEDIDO, COD_CLIENTE, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.cod_pedido = " & txtCodigo.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (pedidos_1.cod_pedido = " & txtCodigo.Text & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"

        'sSQL = "SELECT DISTINCT COD_PEDIDO AS var_codped, DATA_COMPRA, SUBTOTAL, ValorAcrescReal, ValorDescReal, TOTAL AS var_total, TIPO_PAGAMENTO, PAGAMENTO, TIPO_PEDIDO, COD_CLIENTE, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & vTipoPgtoParcelas & "      " & _
            "ORDER BY var_codped"

   'MENSAL
    ElseIf cboCriterioPrinc.Text = "MENSAL" And cboCriterioSec.Text = "" Then
        If cboMes.Text = "" Or cboAno.Text = "" Then Limpar_Grid_Venda: Exit Sub
    
        sSQL = "SELECT DISTINCT COD_PEDIDO AS var_codped, DATA_COMPRA, SUBTOTAL, ValorAcrescReal, ValorDescReal, TOTAL AS var_total, TIPO_PAGAMENTO, PAGAMENTO, TIPO_PEDIDO, COD_CLIENTE, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & vTipoPgtoParcelas & "      " & _
            "ORDER BY var_codped"
        Debug.Print sSQL
            
        'sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, parcelas.FORMA_PGTO AS pFormaPgto, parcelas.VALOR_FINAL AS pValorPgto, parcelas.TIPO_CARTAO, " & _
            "(CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) AS vTipoPgto, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 INNER JOIN  parcelas ON pedidos_1.COD_PEDIDO = parcelas.COD_PEDIDO " & _
            "WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & vTipoPgtoParcelas & "      " & _
            "ORDER BY var_codped"
            
            
   
   'TODOS
    ElseIf cboCriterioPrinc.Text = "TODOS" And cboCriterioSec.Text = "" Then

        sSQL = sSQL & vTABELAS & " Where (pedidos_1.tipo_pedido " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        SQLWhere = " Where (pedidos_1.tipo_pedido " & varTipoConsulta & ") and cancelado = '0' " & vTipoPgtoParcelas & " " & TipoPgto & " "
        
        'sSQL = "SELECT DISTINCT pedidos_1.COD_PEDIDO AS var_codped, pedidos_1.DATA_COMPRA, pedidos_1.SUBTOTAL, pedidos_1.ValorAcrescReal, pedidos_1.ValorDescReal, pedidos_1.TOTAL AS var_total, pedidos_1.TIPO_PAGAMENTO, pedidos_1.PAGAMENTO, pedidos_1.TIPO_PEDIDO, pedidos_1.COD_CLIENTE, parcelas.FORMA_PGTO AS pFormaPgto, parcelas.VALOR_FINAL AS pValorPgto, parcelas.TIPO_CARTAO, " & _
            "(CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) AS vTipoPgto, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 INNER JOIN  parcelas ON pedidos_1.COD_PEDIDO = parcelas.COD_PEDIDO " & _
            "WHERE (pedidos_1.tipo_pedido = " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"
        
        sSQL = "SELECT DISTINCT COD_PEDIDO AS var_codped, DATA_COMPRA, SUBTOTAL, ValorAcrescReal, ValorDescReal, TOTAL AS var_total, TIPO_PAGAMENTO, PAGAMENTO, TIPO_PEDIDO, COD_CLIENTE, " & _
            "(CASE pedidos_1.TIPO_PAGAMENTO WHEN 'À Prazo' THEN pedidos_1.PAGAMENTO ELSE parcelas.FORMA_PGTO END) AS vTipoPgto, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & _
            "ORDER BY var_codped"
        sSQL = "SELECT DISTINCT COD_PEDIDO AS var_codped, DATA_COMPRA, SUBTOTAL, ValorAcrescReal, ValorDescReal, TOTAL AS var_total, TIPO_PAGAMENTO, PAGAMENTO, TIPO_PEDIDO, COD_CLIENTE, " & _
            "(SELECT DISTINCT cliente.Nome FROM pedidos INNER JOIN cliente ON pedidos_1.COD_CLIENTE = cliente.CODIGO WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = '0') AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & ") AS Nome " & _
            "FROM pedidos AS pedidos_1 " & _
            "WHERE (Month(pedidos_1.data_compra) = " & cboMes.ListIndex + 1 & ") And (Year(pedidos_1.data_compra) = " & cboAno & ") AND (pedidos_1.tipo_pedido " & varTipoConsulta & ") AND (pedidos_1.CANCELADO = 0) AND (pedidos_1.STATUS_PEDIDO = 1) " & TipoPgto & " " & vTipoPgtoParcelas & "      " & _
            "ORDER BY var_codped"

   End If
   
   'Filtro cboTipo (TODOS/BALCAO/OFICINA/ALUGUEL) - via subquery, sem alterar as variantes de SELECT acima
   If cboTipo.Text = "BALCÃO" Or cboTipo.Text = "OFICINA" Or cboTipo.Text = "ALUGUEL" Then
      Dim idxOrderTipo As Long
      idxOrderTipo = InStrRev(sSQL, "ORDER BY")
      If idxOrderTipo > 0 Then sSQL = Left(sSQL, idxOrderTipo - 1)
      If cboTipo.Text = "BALCÃO" Then
         If TemTabelasOS() Then
            sSQL = "SELECT * FROM (" & sSQL & ") AS qTipo WHERE NOT EXISTS (SELECT 1 FROM OS WHERE OS.COD_PEDIDO = qTipo.var_codped)"
         Else
            sSQL = "SELECT * FROM (" & sSQL & ") AS qTipo"   'sem OS: toda venda e balcao
         End If
      ElseIf cboTipo.Text = "OFICINA" Then
         If TemTabelasOS() Then
            sSQL = "SELECT * FROM (" & sSQL & ") AS qTipo WHERE EXISTS (SELECT 1 FROM OS WHERE OS.COD_PEDIDO = qTipo.var_codped)"
         Else
            sSQL = "SELECT * FROM (" & sSQL & ") AS qTipo WHERE 1 = 0"   'sem OS: nao ha oficina
         End If
      Else
         sSQL = "SELECT * FROM (" & sSQL & ") AS qTipo WHERE qTipo.TIPO_PEDIDO = 'ALUGUEL'"
      End If
   End If
   
 'SQLCount = "SELECT COUNT (DISTINCT pedidos_1.COD_PEDIDO) AS vQuant " & vTABELAS & " " & SQLWhere & ""
' sSQL = sSQL & " ORDER BY " & INDICE
 
'Debug.Print sSQL

'Aplicar ordenacao pelo INDICE selecionado
Dim idxOrder As Long
idxOrder = InStrRev(sSQL, "ORDER BY")
If idxOrder > 0 Then sSQL = Left(sSQL, idxOrder - 1)
sSQL = sSQL & " ORDER BY " & Replace(INDICE, ";", "")

Set r = dbData.OpenRecordset(sSQL, totalRegistros)
lblQtda.Caption = Format(totalRegistros, "00")

FormatarGrid_Vendas r

If r.State <> 0 Then r.Close
Set r = Nothing

'Envolver sSQL num subquery para adicionar vProd e vServ sem alterar cada variante de SQL
Dim sPrintBase As String
Dim idxOrd As Long
Dim sOrder As String
sPrintBase = sSQL
idxOrd = InStrRev(sPrintBase, "ORDER BY")
If idxOrd > 0 Then sPrintBase = Left(sPrintBase, idxOrd - 1)
sOrder = Replace(Replace(INDICE, ";", ""), "pedidos_1.", "")
sOrder = Replace(sOrder, "total", "var_total")
sOrder = Replace(sOrder, "cod_pedido", "var_codped")
printSQL = "SELECT *, " & _
    "(SELECT ISNULL(SUM(pi.total),0) FROM pedidos_itens pi WHERE pi.cod_pedido=q.var_codped) AS vProd, " & _
    IIf(TemTabelasOS(), "(SELECT ISNULL(SUM(sv.total),0) FROM OS_Servicos_Auto sv INNER JOIN OS ON sv.cod_os=OS.COD_OS WHERE OS.COD_PEDIDO=q.var_codped) AS vServ, ", "0 AS vServ, ") & _
    IIf(TemTabelasOS(), "(SELECT COD_OS FROM OS WHERE OS.COD_PEDIDO=q.var_codped) AS var_CodOS, ", "NULL AS var_CodOS, ") & _
    "CASE q.TIPO_PEDIDO WHEN 'OFICINA' THEN 'OFICINA' WHEN 'VENDA' THEN 'BALCÃO' WHEN 'ALUGUEL' THEN 'ALUGUEL' ELSE q.TIPO_PEDIDO END AS var_tipo_exibicao " & _
    "FROM (" & sPrintBase & ") AS q ORDER BY " & sOrder
End Sub

Public Function SomaGridSeTipo(var_Grid As MSFlexGrid, Col As Integer, ColTipo As Integer, Tipo As String) As Double
   Dim i As Integer, Valor As Currency
   
   Valor = 0
   
   For i = 1 To var_Grid.rows - 1
      If var_Grid.TextMatrix(i, ColTipo) = Tipo Then
         If IsNumeric(var_Grid.TextMatrix(i, Col)) Then
            Valor = Valor + CDbl(var_Grid.TextMatrix(i, Col))
         End If
      End If
   Next
   
   SomaGridSeTipo = Valor
End Function

Public Function SomaGrid(var_Grid As MSFlexGrid, Col As Integer) As Double
   Dim i As Integer, Valor As Currency
   
   Valor = 0
   
   For i = 0 To var_Grid.rows - 1
      If IsNumeric(var_Grid.TextMatrix(i, Col)) Then
         Valor = Valor + CDbl(var_Grid.TextMatrix(i, Col))
      End If
   Next
   
   SomaGrid = Valor
End Function



Private Sub Form_Load()
Set moCombo = New cComboHelper

Set cCfg = sysConfig("TIPO_EMPRESA")
tipoEmpresa = cCfg.Value
Set cCfg = Nothing
   
'limpar o grid

PreencherPrincipal
cboCriterioPrinc.ListIndex = 4

PreencherIndice
cboIndice.ListIndex = 1

PreencherFormaPgto
cboFormaPgto.ListIndex = 2

PreencherTipoConsulta
cboTipo.ListIndex = 0

'PreencherTipoPgto
'cboTipoPgto.ListIndex = 0

'MENSAL ja vem selecionado por padrao - preenche mes/ano atual
cboMes_GotFocus
cboMes.ListIndex = Month(Date) - 1
cboAno_GotFocus
cboAno.ListIndex = 2
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set moCombo = Nothing
End Sub

Private Sub Grid_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
   posX = x
   Label3 = posX
   If Label3.Caption > 0 And Label3.Caption < 149 Then Grid.ToolTipText = ""
   If Label3.Caption > 150 And Label3.Caption < 930 Then Grid.ToolTipText = "Dê um duplo-clique para exibir os itens do Pedido."
   If Label3.Caption > 931 And Label3.Caption < 7230 Then Grid.ToolTipText = ""
   If Label3.Caption > 7231 And Label3.Caption < 8355 Then Grid.ToolTipText = "Dê um duplo-clique para exibir a forma de pgto."
   If Label3.Caption > 8356 And Label3.Caption < 9555 Then Grid.ToolTipText = ""
End Sub

Private Sub mskData_KeyPress(KeyAscii As Integer)
mskData.Mask = "##/##/##"
End Sub


Private Sub txtcodigo_GotFocus()
   SelectControl txtCodigo
End Sub

Private Sub mskFim_GotFocus()
SelectControl mskFim
End Sub

Private Sub mskFim_KeyPress(KeyAscii As Integer)
mskFim.Mask = "##/##/##"
End Sub

Private Sub mskFim_LostFocus()
If mskFim.Text = "" Or mskFim.Text = "__/__/__" Then
   mskFim.Mask = ""
   mskFim.Text = ""
   Exit Sub
Else
   If IsDate(mskFim.Text) Then
      cmdLocalizar.SetFocus
   Else
      ShowMsg "DATA INVÁLIDA!" & vbCrLf & "A data digitada está incompleta ou errada." & vbCrLf & "Verifique e digite novamente.", vbInformation
      mskFim.SetFocus
      SelectControl mskFim
   End If
End If
End Sub

Private Sub mskInicio_GotFocus()
   SelectControl mskInicio
End Sub

Private Sub mskInicio_KeyPress(KeyAscii As Integer)
   mskInicio.Mask = "##/##/##"
End Sub

Sub FormatarGrid_Vendas(rTabela As ADODB.Recordset)
Dim i As Integer
picAguarde.Visible = True
DoEvents
   With Grid
      .Clear
      .Cols = 13
      .rows = 2
      
      .ColWidth(0) = 150
      .ColWidth(1) = 800
      .ColWidth(2) = 700
      .ColWidth(3) = 990
      .ColWidth(4) = 850
      .ColWidth(5) = 3000
      .ColWidth(6) = 1155
      .ColWidth(7) = 1050
      .ColWidth(8) = 1050
      .ColWidth(9) = 700
      .ColWidth(10) = 700
      .ColWidth(11) = 1000
      .ColWidth(12) = 850
     
      .TextMatrix(0, 1) = "PEDIDO"
      .TextMatrix(0, 2) = "OS"
      .TextMatrix(0, 3) = "TIPO"
      .TextMatrix(0, 4) = "DATA"
      .TextMatrix(0, 5) = "NOME DO CLIENTE"
      .TextMatrix(0, 6) = "PRODUTOS"
      .TextMatrix(0, 7) = "SERVIÇOS"
      .TextMatrix(0, 8) = "SUBTOTAL"
      .TextMatrix(0, 9) = "DESC."
      .TextMatrix(0, 10) = "ACRE."
      .TextMatrix(0, 11) = "VALOR"
      .TextMatrix(0, 12) = "FORMA"
      .Redraw = False
      
      'colocar os cabeçalho em negrito
      For i = 0 To .Cols - 1
         .Col = i
         .Row = 0
         .CellFontBold = True
      Next i
      
      .ColAlignment(1) = 3
      .ColAlignment(2) = 3
      .ColAlignment(3) = 3
      .ColAlignment(4) = 3
      i = 1
      
      If Not rTabela Is Nothing Then
         Do While Not rTabela.EOF
            .TextMatrix(.rows - 1, 1) = Format(rTabela("var_codped"), "000000")
            If rTabela("TIPO_PEDIDO") = "OFICINA" Then
                .TextMatrix(.rows - 1, 3) = "OFICINA"
            ElseIf rTabela("TIPO_PEDIDO") = "VENDA" Then
                .TextMatrix(.rows - 1, 3) = "BALCÃO"
            ElseIf rTabela("TIPO_PEDIDO") = "ALUGUEL" Then
                .TextMatrix(.rows - 1, 3) = "ALUGUEL"
            Else
                .TextMatrix(.rows - 1, 3) = rTabela("TIPO_PEDIDO")
            End If
            .TextMatrix(.rows - 1, 4) = Format(rTabela("data_compra"), "dd/mm/yy")
            .TextMatrix(.rows - 1, 5) = ValidateNull(rTabela("nome"))
            Dim rSub As ADODB.Recordset
            Dim lCodPed As Long
            lCodPed = CLng(rTabela("var_codped"))
            RsOpen rSub, IIf(TemTabelasOS(), "SELECT COD_OS FROM OS WHERE COD_PEDIDO=" & lCodPed, "SELECT CONVERT(int, 0) AS COD_OS WHERE 1 = 0")
            If Not rSub.EOF Then
                .TextMatrix(.rows - 1, 2) = Format(rSub("COD_OS"), "000000")
            Else
                .TextMatrix(.rows - 1, 2) = ""
            End If
            rSub.Close
            Dim dProdRaw As Double, dServRaw As Double
            If rTabela("TIPO_PEDIDO") = "ALUGUEL" Then
                'alguel nao usa pedidos_itens (fica em aluguel_cadastro_itens,
                'estrutura diferente, com 2 formatos de linha) - usa direto
                'o VALOR do pedido, ja liquido (ValorDescReal/ValorAcrescReal
                'sempre 0 no fechamento do aluguel - ver Aluguel_Cadastro.frm)
                dProdRaw = rTabela("var_total")
                .TextMatrix(.rows - 1, 6) = Format(dProdRaw, ocMONEY)
            Else
                RsOpen rSub, "SELECT ISNULL(SUM(total),0) AS vProd FROM pedidos_itens WHERE cod_pedido=" & lCodPed
                dProdRaw = rSub("vProd")
                .TextMatrix(.rows - 1, 6) = Format(dProdRaw, ocMONEY)
                rSub.Close
            End If
            RsOpen rSub, IIf(TemTabelasOS(), "SELECT ISNULL(SUM(sv.total),0) AS vServ FROM OS_Servicos_Auto sv INNER JOIN OS ON sv.cod_os=OS.COD_OS WHERE OS.COD_PEDIDO=" & lCodPed, "SELECT CONVERT(money, 0) AS vServ")
            dServRaw = rSub("vServ")
            .TextMatrix(.rows - 1, 7) = Format(dServRaw, ocMONEY)
            rSub.Close
            Set rSub = Nothing
            .TextMatrix(.rows - 1, 8) = Format(rTabela("subtotal"), ocMONEY)
            .TextMatrix(.rows - 1, 9) = Format(rTabela("ValorDescReal"), ocMONEY)
            .TextMatrix(.rows - 1, 10) = Format(rTabela("ValorAcrescReal"), ocMONEY)
            .TextMatrix(.rows - 1, 11) = Format(rTabela("var_total"), ocMONEY)
            .TextMatrix(.rows - 1, 12) = rTabela("tipo_pagamento")
            
'            .TextMatrix(.rows - 1, 9) = Format(rTabela("pvalorPgto"), ocMONEY)
'            .TextMatrix(.rows - 1, 10) = ValidateNull(rTabela("vTipoPgto"))
            'ValidateNull(UCase(rTabela("Nome")))
            rTabela.MoveNext
            .rows = .rows + 1
            i = i + 1
         Loop
      End If
      
      'MUDAR COR DE FONTE DA COLUNA
      For i = 1 To .rows - 1
         .Row = i
         .Col = 1
         .CellForeColor = &HC0&
         .CellFontBold = True
      Next
      
      'MUDAR COR DE FONTE DA COLUNA
      For i = 1 To .rows - 1
         .Row = i
         .Col = 11
         .CellForeColor = &HC0&
         .CellFontBold = True
      Next
      
      'COR DE FUNDO AMARELO CLARO PARA PRODUTOS E SERVICOS
      For i = 1 To .rows - 1
         .Row = i
         .Col = 6
         .CellBackColor = &H80FFFF
         .Col = 7
         .CellBackColor = &H80FFFF
      Next
      
      .rows = .rows - 1
      Grid.Redraw = True
   End With
   
    lblTotalProdutos = Format(SomaGrid(Grid, 6), ocMONEY)
    lblTotalServicos = Format(SomaGrid(Grid, 7), ocMONEY)
    lblTotalBalcao = Format(SomaGridSeTipo(Grid, 11, 3, "BALCÃO"), ocMONEY)
    lblTotalOficina = Format(SomaGridSeTipo(Grid, 11, 3, "OFICINA"), ocMONEY)
    lblTotalAluguel = Format(SomaGridSeTipo(Grid, 11, 3, "ALUGUEL"), ocMONEY)
    lblSubtotal = Format(SomaGrid(Grid, 8), ocMONEY)
    lblTotalDesc = Format(SomaGrid(Grid, 9), ocMONEY)
    lblTotalAcresc = Format(SomaGrid(Grid, 10), ocMONEY)
    lblSubtotalBruto = Format(SomaGrid(Grid, 11), ocMONEY)

    'lblSubtotal.Caption = Format(SomaGrid(Grid, 9), ocMONEY)
    'lblSubtotalBruto.Caption = Format(SomaGrid(Grid, 7), ocMONEY)
    'lblAcresc.Caption = Format(SomaGrid(Grid, 6), ocMONEY)
    'lblTotal.Caption = Format(SomaGrid(Grid, 7), ocMONEY)
    'lblEntrada.Caption = Format(0, ocMONEY)
picAguarde.Visible = False
End Sub


Private Sub mskInicio_LostFocus()
   If mskInicio.Text = "" Or mskInicio.Text = "__/__/__" Then
      mskInicio.Mask = ""
      mskInicio.Text = ""
      Exit Sub
   Else
      If IsDate(mskInicio.Text) Then
         If mskFim.Visible = True Then mskFim.SetFocus
      Else
         ShowMsg "DATA INVÁLIDA!" & vbCrLf & "A data digitada está incompleta ou errada." & vbCrLf & "Verifique e digite novamente.", vbInformation
         mskInicio.SetFocus
         SelectControl mskInicio
      End If
   End If
End Sub
