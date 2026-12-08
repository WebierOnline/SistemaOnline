VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.Form OS_AtendExterno 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Atendimento Externo"
   ClientHeight    =   8040
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   12030
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8040
   ScaleWidth      =   12030
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin TabDlg.SSTab SSTab1 
      Height          =   7275
      Left            =   0
      TabIndex        =   4
      Top             =   720
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   12832
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "CADASTRO"
      TabPicture(0)   =   "OS_AtendExterno.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblOS"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "cmdExcluir"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "cmdCancelar"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "cmdSalvar"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "cmdNovo"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "fraLocalizacao"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "fraAgendamento"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).ControlCount=   7
      TabCaption(1)   =   "CONSULTA"
      TabPicture(1)   =   "OS_AtendExterno.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblQtdVisitas"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "lblTecnicoF"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "lblStatusF"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "cmdAddOS"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "cmdImprimir"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "cmdConverter"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "grdVisitas"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "cboFiltroTecnico"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "cboFiltroStatus"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "fraFiltros"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "fraCriterios"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "cmdEnviarDia"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).ControlCount=   12
      Begin VB.Frame fraCriterios 
         Caption         =   "Critérios"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   -73680
         TabIndex        =   62
         Top             =   1020
         Width           =   6615
         Begin VB.OptionButton optLivre 
            Caption         =   "Livre"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   1620
            TabIndex        =   6
            Top             =   130
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton optProxSemana 
            Caption         =   "Próx. Seamana"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   5100
            TabIndex        =   19
            Top             =   130
            Width           =   1395
         End
         Begin VB.OptionButton optSemana 
            Caption         =   "Semana"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   4140
            TabIndex        =   74
            Top             =   130
            Width           =   915
         End
         Begin VB.OptionButton optAmanha 
            Caption         =   "Amanhã"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   3120
            TabIndex        =   73
            Top             =   130
            Width           =   915
         End
         Begin VB.OptionButton optHoje 
            Caption         =   "Hoje"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   2400
            TabIndex        =   72
            Top             =   130
            Width           =   615
         End
         Begin ChamaleonBtn.chameleonButton cmdCalAte 
            Height          =   315
            Left            =   2520
            TabIndex        =   71
            TabStop         =   0   'False
            Tag             =   "Calendario"
            Top             =   600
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
            MICON           =   "OS_AtendExterno.frx":0038
            PICN            =   "OS_AtendExterno.frx":0054
            PICH            =   "OS_AtendExterno.frx":23A7
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin ChamaleonBtn.chameleonButton cmdCalDe 
            Height          =   315
            Left            =   1140
            TabIndex        =   70
            TabStop         =   0   'False
            Tag             =   "Calendario"
            Top             =   600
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
            MICON           =   "OS_AtendExterno.frx":46FA
            PICN            =   "OS_AtendExterno.frx":4716
            PICH            =   "OS_AtendExterno.frx":6A69
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.ComboBox cboClienteFiltro 
            Height          =   315
            Left            =   60
            TabIndex        =   69
            Top             =   600
            Width           =   6435
         End
         Begin VB.ComboBox cboMes 
            Height          =   315
            Left            =   60
            Sorted          =   -1  'True
            TabIndex        =   64
            Top             =   600
            Visible         =   0   'False
            Width           =   1395
         End
         Begin VB.ComboBox cboAno 
            Height          =   315
            Left            =   1500
            Sorted          =   -1  'True
            TabIndex        =   63
            Top             =   600
            Visible         =   0   'False
            Width           =   1275
         End
         Begin MSMask.MaskEdBox mskFiltroIni 
            Height          =   315
            Left            =   60
            TabIndex        =   65
            Top             =   600
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskFiltroFim 
            Height          =   315
            Left            =   1500
            TabIndex        =   66
            Top             =   600
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin ChamaleonBtn.chameleonButton cmdFiltrar 
            Height          =   315
            Left            =   2920
            TabIndex        =   75
            Top             =   600
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Filtrar"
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
            MICON           =   "OS_AtendExterno.frx":8DBC
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label lblAte 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Até:"
            Height          =   195
            Left            =   1500
            TabIndex        =   68
            Top             =   360
            Width           =   285
         End
         Begin VB.Label lblDe 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "De:"
            Height          =   195
            Left            =   60
            TabIndex        =   67
            Top             =   360
            Width           =   255
         End
      End
      Begin VB.Frame fraFiltros 
         Caption         =   "Filtrros"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   -74940
         TabIndex        =   57
         Top             =   1020
         Width           =   1215
         Begin VB.OptionButton optCliente 
            Caption         =   "Cliente"
            Height          =   195
            Left            =   120
            TabIndex        =   61
            Top             =   780
            Width           =   1035
         End
         Begin VB.OptionButton optPeriodo 
            Caption         =   "Período"
            Height          =   195
            Left            =   120
            TabIndex        =   60
            Top             =   600
            Width           =   1035
         End
         Begin VB.OptionButton optMensal 
            Caption         =   "Mensal"
            Height          =   195
            Left            =   120
            TabIndex        =   59
            Top             =   420
            Value           =   -1  'True
            Width           =   1035
         End
         Begin VB.OptionButton optTodos 
            Caption         =   "Todos"
            Height          =   195
            Left            =   120
            TabIndex        =   58
            Top             =   240
            Width           =   1035
         End
      End
      Begin VB.Frame fraAgendamento 
         Caption         =   "Agendamento"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2955
         Left            =   60
         TabIndex        =   33
         Top             =   360
         Width           =   10035
         Begin ChamaleonBtn.chameleonButton cmdCal1 
            Height          =   315
            Left            =   2940
            TabIndex        =   52
            TabStop         =   0   'False
            Tag             =   "Calendario"
            Top             =   480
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
            MICON           =   "OS_AtendExterno.frx":8DD8
            PICN            =   "OS_AtendExterno.frx":8DF4
            PICH            =   "OS_AtendExterno.frx":B147
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.TextBox txtProblema 
            Height          =   1335
            Left            =   120
            MaxLength       =   500
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   43
            Top             =   1110
            Width           =   9765
         End
         Begin VB.CheckBox chkAvisoTecnico 
            Caption         =   "Avisar o técnico"
            Height          =   195
            Left            =   7080
            TabIndex        =   41
            Top             =   600
            Width           =   1515
         End
         Begin VB.ComboBox cboStatus 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   120
            Style           =   2  'Dropdown List
            TabIndex        =   39
            Top             =   510
            Width           =   1550
         End
         Begin VB.ComboBox cboTecnico 
            Height          =   315
            Left            =   4140
            Style           =   2  'Dropdown List
            TabIndex        =   37
            Top             =   510
            Width           =   2850
         End
         Begin MSMask.MaskEdBox mskData 
            Height          =   315
            Left            =   1680
            TabIndex        =   50
            Top             =   510
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskHora 
            Height          =   315
            Left            =   3300
            TabIndex        =   51
            Top             =   510
            Width           =   795
            _ExtentX        =   1402
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin ChamaleonBtn.chameleonButton cmdCadastroFunc 
            Height          =   315
            Left            =   7980
            TabIndex        =   79
            Top             =   2520
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Cadastro Funcionário"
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
            MICON           =   "OS_AtendExterno.frx":D49A
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Problema relatado pelo cliente"
            Height          =   195
            Left            =   120
            TabIndex        =   42
            Top             =   900
            Width           =   2295
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Hora"
            Height          =   195
            Left            =   3300
            TabIndex        =   40
            Top             =   300
            Width           =   360
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Status da visita"
            Height          =   195
            Left            =   120
            TabIndex        =   38
            Top             =   300
            Width           =   1155
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Técnico"
            Height          =   195
            Left            =   4140
            TabIndex        =   36
            Top             =   300
            Width           =   585
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Data agendada"
            Height          =   195
            Left            =   1680
            TabIndex        =   34
            Top             =   300
            Width           =   1110
         End
      End
      Begin VB.Frame fraLocalizacao 
         Caption         =   "Cliente e Local"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3375
         Left            =   60
         TabIndex        =   7
         Top             =   3420
         Width           =   10035
         Begin VB.ComboBox cboCidade 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            ItemData        =   "OS_AtendExterno.frx":D4B6
            Left            =   780
            List            =   "OS_AtendExterno.frx":D4B8
            TabIndex        =   30
            Top             =   1740
            Width           =   2535
         End
         Begin VB.ComboBox cboEstado 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            ItemData        =   "OS_AtendExterno.frx":D4BA
            Left            =   120
            List            =   "OS_AtendExterno.frx":D4BC
            TabIndex        =   29
            Top             =   1740
            Width           =   615
         End
         Begin VB.TextBox txtCodCliente 
            Appearance      =   0  'Flat
            Height          =   255
            Left            =   6420
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   300
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.ComboBox cboCliente 
            BackColor       =   &H00C0FFFF&
            Height          =   315
            Left            =   120
            TabIndex        =   25
            Top             =   540
            Width           =   7095
         End
         Begin VB.TextBox txtReferencia 
            Height          =   315
            Left            =   4500
            MaxLength       =   100
            TabIndex        =   23
            Top             =   1740
            Width           =   4500
         End
         Begin VB.TextBox txtBairro 
            Height          =   315
            Left            =   8160
            MaxLength       =   60
            TabIndex        =   17
            Top             =   1080
            Width           =   1725
         End
         Begin VB.TextBox txtComplemento 
            Height          =   315
            Left            =   120
            MaxLength       =   60
            TabIndex        =   15
            Top             =   2310
            Width           =   1950
         End
         Begin VB.TextBox txtNumero 
            Height          =   315
            Left            =   7230
            MaxLength       =   10
            TabIndex        =   13
            Top             =   1110
            Width           =   900
         End
         Begin VB.TextBox txtEndereco 
            Height          =   315
            Left            =   2160
            MaxLength       =   100
            TabIndex        =   11
            Top             =   1110
            Width           =   5000
         End
         Begin VB.ComboBox cboLocal 
            Height          =   315
            Left            =   120
            TabIndex        =   9
            Top             =   1110
            Width           =   1980
         End
         Begin ChamaleonBtn.chameleonButton cmdBuscarEndereco 
            Height          =   315
            Left            =   7260
            TabIndex        =   26
            Top             =   540
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Buscar Endereço"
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
            MICON           =   "OS_AtendExterno.frx":D4BE
            UMCOL           =   -1  'True
            SOFT            =   0   'False
            PICPOS          =   0
            NGREY           =   0   'False
            FX              =   0
            HAND            =   0   'False
            CHECK           =   0   'False
            VALUE           =   0   'False
         End
         Begin MSMask.MaskEdBox mskCEP 
            Height          =   315
            Left            =   3360
            TabIndex        =   31
            Top             =   1740
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            BackColor       =   12648447
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskCelular 
            Height          =   315
            Left            =   2160
            TabIndex        =   32
            Top             =   2310
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   "_"
         End
         Begin ChamaleonBtn.chameleonButton cmdAtualizarEndereco 
            Height          =   315
            Left            =   3660
            TabIndex        =   44
            Top             =   2340
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BTYPE           =   3
            TX              =   "Atualizar endereço do cliente"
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
            MICON           =   "OS_AtendExterno.frx":D4DA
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
            Left            =   120
            TabIndex        =   27
            Top             =   300
            Width           =   480
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Celular"
            Height          =   195
            Left            =   2100
            TabIndex        =   24
            Top             =   2100
            Width           =   480
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Referência"
            Height          =   195
            Left            =   4500
            TabIndex        =   22
            Top             =   1500
            Width           =   780
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "CEP"
            Height          =   195
            Left            =   3360
            TabIndex        =   21
            Top             =   1500
            Width           =   300
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "UF"
            Height          =   195
            Left            =   120
            TabIndex        =   20
            Top             =   1500
            Width           =   195
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Cidade"
            Height          =   195
            Left            =   780
            TabIndex        =   18
            Top             =   1500
            Width           =   450
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Bairro"
            Height          =   195
            Left            =   8160
            TabIndex        =   16
            Top             =   870
            Width           =   450
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Complemento"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   2100
            Width           =   960
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Número"
            Height          =   195
            Left            =   7230
            TabIndex        =   12
            Top             =   900
            Width           =   540
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Endereço"
            Height          =   195
            Left            =   2160
            TabIndex        =   10
            Top             =   900
            Width           =   690
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Local"
            Height          =   195
            Left            =   120
            TabIndex        =   8
            Top             =   900
            Width           =   420
         End
      End
      Begin ChamaleonBtn.chameleonButton cmdNovo 
         Height          =   495
         Left            =   10200
         TabIndex        =   45
         Top             =   420
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   873
         BTYPE           =   3
         TX              =   "NOVO"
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
         MICON           =   "OS_AtendExterno.frx":D4F6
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
         Height          =   495
         Left            =   10200
         TabIndex        =   47
         Top             =   960
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   873
         BTYPE           =   3
         TX              =   "SALVAR"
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
         MICON           =   "OS_AtendExterno.frx":D512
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
         Height          =   495
         Left            =   10200
         TabIndex        =   48
         Top             =   1500
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   873
         BTYPE           =   3
         TX              =   "CANCELAR"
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
         MICON           =   "OS_AtendExterno.frx":D52E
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
         Height          =   495
         Left            =   10200
         TabIndex        =   49
         Top             =   2040
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   873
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
         MICON           =   "OS_AtendExterno.frx":D54A
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.ComboBox cboFiltroStatus 
         Height          =   315
         Left            =   -74925
         Style           =   2  'Dropdown List
         TabIndex        =   46
         Top             =   660
         Width           =   1800
      End
      Begin VB.ComboBox cboFiltroTecnico 
         Height          =   315
         Left            =   -72975
         Style           =   2  'Dropdown List
         TabIndex        =   54
         Top             =   660
         Width           =   1980
      End
      Begin MSFlexGridLib.MSFlexGrid grdVisitas 
         Height          =   4695
         Left            =   -74940
         TabIndex        =   55
         Top             =   2160
         Width           =   11820
         _ExtentX        =   20849
         _ExtentY        =   8281
         _Version        =   393216
         Cols            =   10
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin ChamaleonBtn.chameleonButton cmdConverter 
         Height          =   315
         Left            =   -74940
         TabIndex        =   76
         Top             =   6900
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Converter em OS"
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
         MICON           =   "OS_AtendExterno.frx":D566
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
         Left            =   -71820
         TabIndex        =   78
         Top             =   6900
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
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
         MICON           =   "OS_AtendExterno.frx":D582
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdEnviarDia 
         Height          =   315
         Left            =   -70260
         TabIndex        =   80
         Top             =   6900
         Width           =   2100
         _ExtentX        =   2566
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Enviar visitas do dia"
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
         MICON           =   "OS_AtendExterno.frx":D582
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdAddOS 
         Height          =   315
         Left            =   -73380
         TabIndex        =   77
         Top             =   6900
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         BTYPE           =   3
         TX              =   "Adicionar OS"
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
         MICON           =   "OS_AtendExterno.frx":D59E
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label lblStatusF 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Status"
         Height          =   195
         Left            =   -74925
         TabIndex        =   35
         Top             =   420
         Width           =   495
      End
      Begin VB.Label lblTecnicoF 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Técnico"
         Height          =   195
         Left            =   -72975
         TabIndex        =   53
         Top             =   420
         Width           =   600
      End
      Begin VB.Label lblQtdVisitas 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "0 visita(s)"
         Height          =   195
         Left            =   -63840
         TabIndex        =   56
         Top             =   7020
         Width           =   660
      End
      Begin VB.Label lblOS 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "OS"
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
         Left            =   9540
         TabIndex        =   5
         Top             =   600
         Width           =   195
      End
   End
   Begin VB.PictureBox Picture5 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   675
      Left            =   0
      ScaleHeight     =   645
      ScaleWidth      =   11925
      TabIndex        =   0
      Top             =   0
      Width           =   11955
      Begin VB.TextBox txtCodVisita 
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
         Left            =   10740
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ATENDIMENTO EXTERNO (VISITA)"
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
         Left            =   960
         TabIndex        =   3
         Top             =   120
         Width           =   5130
      End
      Begin VB.Image Image1 
         Height          =   555
         Left            =   60
         Picture         =   "OS_AtendExterno.frx":D5BA
         Top             =   60
         Width           =   675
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
         Left            =   10260
         TabIndex        =   2
         Top             =   120
         Width           =   420
      End
   End
End
Attribute VB_Name = "OS_AtendExterno"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Agenda de visitas tecnicas (atendimento externo) - tabelas OS_Atendimento_Externo e OS_Atendimento_Externo_OS (script 200).
'A visita e independente da OS: depois do feedback do tecnico ela e convertida em 1 ou mais OS (uma por equipamento).
'Uso: OS_AtendExterno.Abrir   (modal)

Private Const MASC_DATA As String = "##/##/##"
Private Const MASC_HORA As String = "##:##"
Private Const MASC_CEP As String = "##.###-###"
Private Const MASC_CEL As String = "(##) #####-####"
Private Const MASC_FONE As String = "(##) ####-####"

Private moCombo As cComboHelper
Private mCodVisita As Long
Private mCodUF As Long
Private mCodCid As Long
Private mCodIBGE As String
Private mCarregando As Boolean
Private mFalhou As Boolean

'------------------------------------------------------------------ utilitarios

Private Function EA(ByVal s As String) As String
    EA = Replace(s, "'", "''")
End Function

Private Function TxtNulo(ByVal s As String, ByVal nMax As Long) As String
    'texto SQL (cortado no tamanho da coluna): NULL quando vazio
    s = Trim$(s)
    If Len(s) > nMax Then s = Left$(s, nMax)
    If s = "" Then
        TxtNulo = "NULL"
    Else
        TxtNulo = "'" & EA(s) & "'"
    End If
End Function

Private Function Nz(ByVal v As Variant) As String
    If IsNull(v) Then
        Nz = ""
    Else
        Nz = CStr(v)
    End If
End Function

Private Function dig(ByVal s As String) As String
Dim i As Long
Dim c As String
For i = 1 To Len(s)
    c = Mid$(s, i, 1)
    If c >= "0" And c <= "9" Then dig = dig & c
Next i
End Function

Private Function FormatarMasc(ByVal sd As String, ByVal sMasc As String) As String
'aplica os digitos na mascara (# = digito); o que faltar vira "_"
Dim i As Long
Dim j As Long
Dim c As String
Dim r As String
j = 1
For i = 1 To Len(sMasc)
    c = Mid$(sMasc, i, 1)
    If c = "#" Then
        If j <= Len(sd) Then
            r = r & Mid$(sd, j, 1)
            j = j + 1
        Else
            r = r & "_"
        End If
    Else
        r = r & c
    End If
Next i
FormatarMasc = r
End Function

Private Sub LimparMsk(msk As MaskEdBox, ByVal sMasc As String)
'campo vazio fica SEM mascara visivel; a mascara so aparece quando comeca a digitar (KeyPress)
msk.Mask = ""
msk.Text = ""
End Sub

Private Sub SetMsk(msk As MaskEdBox, ByVal sMasc As String, ByVal sTexto As String)
Dim sd As String
sd = dig(sTexto)
LimparMsk msk, sMasc
If sd = "" Then Exit Sub
On Error Resume Next
msk.Text = FormatarMasc(sd, sMasc)
If Err.Number <> 0 Then
    Err.Clear
    LimparMsk msk, sMasc
End If
End Sub

Private Sub SetCel(ByVal sTexto As String)
'celular (11 digitos) ou fixo (10 digitos)
If Len(dig(sTexto)) = 10 Then
    SetMsk mskCelular, MASC_FONE, sTexto
Else
    SetMsk mskCelular, MASC_CEL, sTexto
End If
End Sub

Private Function GetCel() As String
'devolve o telefone formatado, ou "" se nao completo
Dim sd As String
sd = dig(mskCelular.ClipText)
If Len(sd) = 11 Then
    GetCel = FormatarMasc(sd, MASC_CEL)
ElseIf Len(sd) = 10 Then
    GetCel = FormatarMasc(sd, MASC_FONE)
Else
    GetCel = ""
End If
End Function

Private Function GetCEP() As String
Dim sd As String
sd = dig(mskCEP.ClipText)
If Len(sd) = 8 Then GetCEP = FormatarMasc(sd, MASC_CEP)
End Function

Private Sub SelTexto(cbo As ComboBox, ByVal sTexto As String)
'seleciona o item pelo texto; se nao existir, em combo editavel deixa o texto digitado
Dim i As Long
cbo.ListIndex = -1
For i = 0 To cbo.ListCount - 1
    If UCase$(cbo.List(i)) = UCase$(sTexto) Then
        cbo.ListIndex = i
        Exit Sub
    End If
Next i
On Error Resume Next
cbo.Text = sTexto
End Sub

Private Sub SelItemData(cbo As ComboBox, ByVal v As Long)
Dim i As Long
cbo.ListIndex = -1
For i = 0 To cbo.ListCount - 1
    If cbo.ItemData(i) = v Then
        cbo.ListIndex = i
        Exit For
    End If
Next i
End Sub

Private Sub Foco(ctl As Object)
On Error Resume Next
ctl.SetFocus
End Sub

'------------------------------------------------------------------ abertura

Public Sub Abrir()
'nao modal (dona = OS_Recapadora): a previa do relatorio e nao modal e daria erro 401 sobre um form modal
Me.Show vbModeless, OS_Recapadora
End Sub

Private Sub Form_Load()
Dim r As ADODB.Recordset
Dim sErr As String

On Error GoTo deuErro

Set moCombo = New cComboHelper
mCarregando = True

'confere se o script 200 ja rodou
Set r = dbData.OpenRecordset("SELECT TOP 1 COD_CLIENTE, AVISO_TECNICO FROM OS_Atendimento_Externo;")
If r.State <> 0 Then r.Close
Set r = Nothing
Set r = dbData.OpenRecordset("SELECT TOP 1 COD_VISITA FROM OS_Atendimento_Externo_OS;")
If r.State <> 0 Then r.Close
Set r = Nothing

CarregarCombos
ConfigurarGrid
ConfigurarFiltros
LimparCampos
Modo False
SSTab1.Tab = 0
mCarregando = False
Exit Sub

deuErro:
sErr = Err.Description
mCarregando = False
mFalhou = True
MsgBox "N" & ChrW$(227) & "o foi poss" & ChrW$(237) & "vel abrir a agenda de visitas." & vbCrLf & sErr & vbCrLf & vbCrLf & _
       "Verifique se o script 200 (OS - Atendimento Externo.sql) foi executado.", vbExclamation, "Atendimento Externo"
End Sub

Private Sub Form_Activate()
If mFalhou Then
    mFalhou = False
    Unload Me
End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
Set moCombo = Nothing
End Sub

Private Sub CarregarCombos()
Dim r As ADODB.Recordset
Dim i As Long

cboLocal.Clear
cboLocal.AddItem "CASA"
cboLocal.AddItem "TRABALHO"
cboLocal.AddItem "LOJA"
cboLocal.AddItem "OBRA"
cboLocal.AddItem "OUTRO"

cboStatus.Clear
cboStatus.AddItem "AGENDADA"
cboStatus.AddItem "EM DESLOCAMENTO"
cboStatus.AddItem "REALIZADA"
cboStatus.AddItem "CANCELADA"
cboStatus.AddItem "CONVERTIDA"

cboMes.Clear
cboMes.AddItem "JANEIRO"
cboMes.ItemData(cboMes.NewIndex) = 1
cboMes.AddItem "FEVEREIRO"
cboMes.ItemData(cboMes.NewIndex) = 2
cboMes.AddItem "MAR" & ChrW$(199) & "O"
cboMes.ItemData(cboMes.NewIndex) = 3
cboMes.AddItem "ABRIL"
cboMes.ItemData(cboMes.NewIndex) = 4
cboMes.AddItem "MAIO"
cboMes.ItemData(cboMes.NewIndex) = 5
cboMes.AddItem "JUNHO"
cboMes.ItemData(cboMes.NewIndex) = 6
cboMes.AddItem "JULHO"
cboMes.ItemData(cboMes.NewIndex) = 7
cboMes.AddItem "AGOSTO"
cboMes.ItemData(cboMes.NewIndex) = 8
cboMes.AddItem "SETEMBRO"
cboMes.ItemData(cboMes.NewIndex) = 9
cboMes.AddItem "OUTUBRO"
cboMes.ItemData(cboMes.NewIndex) = 10
cboMes.AddItem "NOVEMBRO"
cboMes.ItemData(cboMes.NewIndex) = 11
cboMes.AddItem "DEZEMBRO"
cboMes.ItemData(cboMes.NewIndex) = 12
SelItemData cboMes, Month(Date)
cboAno.Clear
For i = 0 To 4
    cboAno.AddItem CStr(Year(Date) - i)
Next i
SelTexto cboAno, CStr(Year(Date))

cboFiltroStatus.Clear
cboFiltroStatus.AddItem "TODOS"
cboFiltroStatus.AddItem "AGENDADA"
cboFiltroStatus.AddItem "EM DESLOCAMENTO"
cboFiltroStatus.AddItem "REALIZADA"
cboFiltroStatus.AddItem "CANCELADA"
cboFiltroStatus.AddItem "CONVERTIDA"
cboFiltroStatus.ListIndex = 0

cboTecnico.Clear
cboFiltroTecnico.Clear
cboFiltroTecnico.AddItem "TODOS"
cboFiltroTecnico.ItemData(cboFiltroTecnico.NewIndex) = 0
Set r = dbData.OpenRecordset("SELECT DISTINCT nome, codigo FROM funcionario ORDER BY nome;")
Do While Not r.EOF
    cboTecnico.AddItem r("nome")
    cboTecnico.ItemData(cboTecnico.NewIndex) = r("codigo")
    cboFiltroTecnico.AddItem r("nome")
    cboFiltroTecnico.ItemData(cboFiltroTecnico.NewIndex) = r("codigo")
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
cboFiltroTecnico.ListIndex = 0
End Sub

'------------------------------------------------------------------ modo / limpeza

Private Sub Modo(ByVal bEdicao As Boolean)
fraLocalizacao.Enabled = bEdicao
fraAgendamento.Enabled = bEdicao
cmdNovo.Enabled = Not bEdicao
cmdSalvar.Enabled = bEdicao
cmdCancelar.Enabled = bEdicao
cmdExcluir.Enabled = (bEdicao And mCodVisita > 0)
End Sub

Private Sub LimparCampos()
mCarregando = True
mCodVisita = 0
mCodUF = 0
mCodCid = 0
mCodIBGE = ""
txtCodVisita.Text = ""
lblOS.Caption = ""
txtCodCliente.Text = ""
cboCliente.Text = ""
cboLocal.ListIndex = 0
txtEndereco.Text = ""
txtNumero.Text = ""
txtComplemento.Text = ""
txtBairro.Text = ""
cboEstado.Text = ""
cboCidade.Text = ""
LimparMsk mskCEP, MASC_CEP
txtReferencia.Text = ""
LimparMsk mskCelular, MASC_CEL
LimparMsk mskData, MASC_DATA
LimparMsk mskHora, MASC_HORA
cboTecnico.ListIndex = -1
cboStatus.ListIndex = 0
chkAvisoTecnico.Value = vbChecked
txtProblema.Text = ""
mCarregando = False
End Sub

Private Sub cmdNovo_Click()
LimparCampos
SetMsk mskData, MASC_DATA, Format(Date, "ddmmyy")
Modo True
Foco cboCliente
End Sub

Private Sub cmdCancelar_Click()
LimparCampos
Modo False
End Sub

'------------------------------------------------------------------ cliente / endereco

Private Sub CboCliente_GotFocus()
Dim r As ADODB.Recordset
Dim sTxt As String
Dim sCod As String

sTxt = cboCliente.Text
sCod = txtCodCliente.Text
cboCliente.Clear
Set r = dbData.OpenRecordset("SELECT DISTINCT nome, codigo FROM cliente ORDER BY nome;")
Do While Not r.EOF
    cboCliente.AddItem r("nome")
    cboCliente.ItemData(cboCliente.NewIndex) = r("codigo")
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing

cboCliente.Text = sTxt
txtCodCliente.Text = sCod
cboCliente.SelStart = 0
cboCliente.SelLength = Len(cboCliente.Text)
moCombo.AttachTo cboCliente
End Sub

Private Sub CboCliente_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboCliente_Click()
If mCarregando Then Exit Sub
If cboCliente.ListIndex < 0 Then Exit Sub
txtCodCliente.Text = CStr(cboCliente.ItemData(cboCliente.ListIndex))
ClienteEscolhido
End Sub

Private Sub CboCliente_LostFocus()
'confere se o texto bate com um cliente da lista (so valida; nao mexe no foco)
Dim i As Long
If mCarregando Then Exit Sub
txtCodCliente.Text = ""
For i = 0 To cboCliente.ListCount - 1
    If UCase$(cboCliente.List(i)) = UCase$(Trim$(cboCliente.Text)) Then
        txtCodCliente.Text = CStr(cboCliente.ItemData(i))
        Exit For
    End If
Next i
End Sub

Private Sub ClienteEscolhido()
'cliente novo na visita: traz o endereco do cadastro se o endereco ainda esta em branco
If Trim$(txtEndereco.Text) = "" Then PuxarEnderecoCliente
End Sub

Private Sub PuxarEnderecoCliente()
'copia o endereco do cadastro do cliente para a visita (NAO altera o cliente)
Dim r As ADODB.Recordset
Dim sCod As String

sCod = Trim$(txtCodCliente.Text)
If Not IsNumeric(sCod) Then Exit Sub

Set r = dbData.OpenRecordset("SELECT endereco, numero, complemento, bairro, cidade, estado, cep, ponto_de_referencia, celular, CodigoIBGE " & _
                             "FROM cliente WHERE codigo = " & CLng(sCod) & ";")
If Not r.EOF Then
    mCarregando = True
    txtEndereco.Text = Nz(r("endereco"))
    txtNumero.Text = Nz(r("numero"))
    txtComplemento.Text = Nz(r("complemento"))
    txtBairro.Text = Nz(r("bairro"))
    cboEstado.Text = Nz(r("estado"))
    cboCidade.Text = Nz(r("cidade"))
    SetMsk mskCEP, MASC_CEP, Nz(r("cep"))
    txtReferencia.Text = Nz(r("ponto_de_referencia"))
    If dig(mskCelular.ClipText) = "" Then SetCel Nz(r("celular"))
    mCodIBGE = dig(Nz(r("CodigoIBGE")))
    mCarregando = False
    ResolverCidade
End If
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub cmdBuscarEndereco_Click()
If Not IsNumeric(txtCodCliente.Text) Then
    MsgBox "Escolha o cliente primeiro.", vbExclamation, "Atendimento Externo"
    Foco cboCliente
    Exit Sub
End If
If Trim$(txtEndereco.Text) <> "" Then
    If MsgBox("Substituir o endere" & ChrW$(231) & "o digitado pelo endere" & ChrW$(231) & "o do cadastro do cliente?", vbQuestion + vbYesNo, "Atendimento Externo") = vbNo Then Exit Sub
End If
PuxarEnderecoCliente
End Sub

Private Sub cmdAtualizarEndereco_Click()
'grava o endereco desta visita no cadastro do cliente (acao explicita do usuario)
Dim sSQL As String
Dim sErr As String

If Not IsNumeric(txtCodCliente.Text) Then
    MsgBox "Escolha o cliente primeiro.", vbExclamation, "Atendimento Externo"
    Exit Sub
End If
If Trim$(txtEndereco.Text) = "" Then
    MsgBox "Informe o endere" & ChrW$(231) & "o.", vbExclamation, "Atendimento Externo"
    Exit Sub
End If
If MsgBox("Isto ALTERA o endere" & ChrW$(231) & "o no cadastro do cliente " & cboCliente.Text & "." & vbCrLf & _
          "Deseja continuar?", vbQuestion + vbYesNo + vbDefaultButton2, "Atendimento Externo") = vbNo Then Exit Sub

On Error GoTo deuErro
ResolverCidade
sSQL = "UPDATE cliente SET endereco = " & TxtNulo(txtEndereco.Text, 100) & ", numero = " & TxtNulo(txtNumero.Text, 10) & _
       ", complemento = " & TxtNulo(txtComplemento.Text, 60) & ", bairro = " & TxtNulo(txtBairro.Text, 60) & _
       ", cidade = " & TxtNulo(cboCidade.Text, 60) & ", estado = " & TxtNulo(cboEstado.Text, 2) & _
       ", cep = " & TxtNulo(GetCEP(), 10) & ", ponto_de_referencia = " & TxtNulo(txtReferencia.Text, 100)
If Len(mCodIBGE) = 7 Then sSQL = sSQL & ", CodigoIBGE = " & mCodIBGE
sSQL = sSQL & " WHERE codigo = " & CLng(txtCodCliente.Text)
dbData.Execute sSQL
MsgBox "Cadastro do cliente atualizado.", vbInformation, "Atendimento Externo"
Exit Sub

deuErro:
sErr = Err.Description
MsgBox "Erro ao atualizar o cliente: " & sErr, vbExclamation, "Atendimento Externo"
End Sub

'------------------------------------------------------------------ estado / cidade / CEP (mesmo padrao do Clientes_Cadastro)

Private Sub ResolverCidade()
'descobre mCodUF / mCodCid / mCodIBGE a partir do texto de estado e cidade
Dim r As ADODB.Recordset
Dim sUF As String
Dim sCid As String

sUF = UCase$(Trim$(cboEstado.Text))
sCid = Trim$(cboCidade.Text)
mCodUF = 0
mCodCid = 0
If sUF = "" Then Exit Sub

Set r = dbData.OpenRecordset("SELECT TOP 1 IdEstado FROM CIDADE WHERE UF = '" & EA(sUF) & "';")
If Not r.EOF Then mCodUF = r("IdEstado")
If r.State <> 0 Then r.Close
Set r = Nothing

If sCid = "" Or mCodUF = 0 Then Exit Sub
Set r = dbData.OpenRecordset("SELECT TOP 1 ID, CodigoMunicipio FROM CIDADE WHERE IdEstado = " & mCodUF & " AND NOME = '" & EA(sCid) & "';")
If Not r.EOF Then
    mCodCid = r("ID")
    mCodIBGE = dig(Nz(r("CodigoMunicipio")))
End If
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub cboEstado_GotFocus()
Dim r As ADODB.Recordset
Dim sTxt As String

sTxt = cboEstado.Text
cboEstado.Clear
Set r = dbData.OpenRecordset("SELECT DISTINCT UF, IdEstado FROM CIDADE ORDER BY UF;")
Do While Not r.EOF
    cboEstado.AddItem Nz(r("UF"))
    cboEstado.ItemData(cboEstado.NewIndex) = r("IdEstado")
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
cboEstado.Text = sTxt
moCombo.AttachTo cboEstado
End Sub

Private Sub cboEstado_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboEstado_Click()
Dim lAnt As Long
If mCarregando Then Exit Sub
If cboEstado.ListIndex < 0 Then Exit Sub
lAnt = mCodUF
mCodUF = cboEstado.ItemData(cboEstado.ListIndex)
If lAnt <> mCodUF Then
    'trocou de estado: a cidade e o CEP antigos nao valem mais
    mCarregando = True
    cboCidade.Text = ""
    LimparMsk mskCEP, MASC_CEP
    mCarregando = False
    mCodCid = 0
    mCodIBGE = ""
End If
End Sub

Private Sub cboEstado_LostFocus()
If mCarregando Then Exit Sub
If cboEstado.Text = "" Then
    mCodUF = 0
ElseIf cboEstado.ListIndex < 0 Then
    ResolverCidade
End If
End Sub

Private Sub cboCidade_GotFocus()
Dim r As ADODB.Recordset
Dim sTxt As String

If mCodUF = 0 Then ResolverCidade
sTxt = cboCidade.Text
cboCidade.Clear
If mCodUF = 0 Then
    cboCidade.Text = sTxt
    Exit Sub
End If

Set r = dbData.OpenRecordset("SELECT DISTINCT NOME, ID FROM CIDADE WHERE IdEstado = " & mCodUF & " ORDER BY NOME;")
Do While Not r.EOF
    cboCidade.AddItem Nz(r("NOME"))
    cboCidade.ItemData(cboCidade.NewIndex) = r("ID")
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
cboCidade.Text = sTxt
moCombo.AttachTo cboCidade
End Sub

Private Sub cboCidade_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboCidade_Click()
Dim r As ADODB.Recordset

If mCarregando Then Exit Sub
If cboCidade.ListIndex < 0 Then Exit Sub
mCodCid = cboCidade.ItemData(cboCidade.ListIndex)

'a cidade preenche o CEP e o codigo IBGE
Set r = dbData.OpenRecordset("SELECT CodigoMunicipio, CEP FROM CIDADE WHERE ID = " & mCodCid & ";")
If Not r.EOF Then
    mCodIBGE = dig(Nz(r("CodigoMunicipio")))
    SetMsk mskCEP, MASC_CEP, Nz(r("CEP"))
End If
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub

Private Sub cboCidade_LostFocus()
If mCarregando Then Exit Sub
If Trim$(cboCidade.Text) = "" Then
    mCodCid = 0
    mCodIBGE = ""
ElseIf cboCidade.ListIndex < 0 Then
    ResolverCidade
End If
End Sub

Private Sub mskCep_KeyPress(KeyAscii As Integer)
If mskCEP.Mask = "" Then mskCEP.Mask = MASC_CEP
End Sub

Private Sub mskCep_LostFocus()
'o CEP preenche cidade e estado (se a cidade ainda esta vazia); se a cidade nao tinha CEP, aprende este
Dim r As ADODB.Recordset
Dim sCEP As String

If mCarregando Then Exit Sub
sCEP = GetCEP()
If sCEP = "" Then
    If dig(mskCEP.ClipText) = "" Then LimparMsk mskCEP, MASC_CEP
    Exit Sub
End If

If Trim$(cboCidade.Text) = "" Then
    Set r = dbData.OpenRecordset("SELECT TOP 1 ID, NOME, UF, IdEstado, CodigoMunicipio FROM CIDADE WHERE CEP = '" & sCEP & "';")
    If Not r.EOF Then
        mCarregando = True
        cboEstado.Text = Nz(r("UF"))
        cboCidade.Text = Nz(r("NOME"))
        mCarregando = False
        mCodUF = r("IdEstado")
        mCodCid = r("ID")
        mCodIBGE = dig(Nz(r("CodigoMunicipio")))
    End If
    If r.State <> 0 Then r.Close
    Set r = Nothing
ElseIf mCodCid > 0 Then
    Set r = dbData.OpenRecordset("SELECT CEP FROM CIDADE WHERE ID = " & mCodCid & ";")
    If Not r.EOF Then
        If IsNull(r("CEP")) Then dbData.Execute "UPDATE CIDADE SET CEP = '" & sCEP & "' WHERE ID = " & mCodCid
    End If
    If r.State <> 0 Then r.Close
    Set r = Nothing
End If
End Sub

'------------------------------------------------------------------ data / hora / celular

Private Sub mskData_KeyPress(KeyAscii As Integer)
If mskData.Mask = "" Then mskData.Mask = MASC_DATA
End Sub

Private Sub mskHora_KeyPress(KeyAscii As Integer)
If mskHora.Mask = "" Then mskHora.Mask = MASC_HORA
End Sub

Private Sub mskCelular_KeyPress(KeyAscii As Integer)
If mskCelular.Mask = "" Then mskCelular.Mask = MASC_CEL
End Sub

Private Sub mskCelular_LostFocus()
If dig(mskCelular.ClipText) = "" Then LimparMsk mskCelular, MASC_CEL
End Sub

Private Sub cmdCal1_Click()
Dim varData As Variant
Dim fCal As Calendario

varData = Empty
Set fCal = New Calendario
fCal.Show vbModal
varData = fCal.DateSelected
Unload fCal
Set fCal = Nothing

If Not IsDate(varData) Then Exit Sub
If varData = 0 Then Exit Sub
SetMsk mskData, MASC_DATA, Format(varData, "ddmmyy")
Foco mskData
End Sub

'------------------------------------------------------------------ gravar / excluir

Private Function CelularTecnico(ByVal lCod As Long) As String
Dim r As ADODB.Recordset
Set r = dbData.OpenRecordset("SELECT TOP 1 CELULAR FROM funcionario WHERE codigo = " & lCod & ";")
If Not r.EOF Then CelularTecnico = dig(Nz(r("CELULAR")))
If r.State <> 0 Then r.Close
Set r = Nothing
End Function

Private Function ValidarCampos() As Boolean
Dim sh As String

ValidarCampos = False

If Not IsNumeric(txtCodCliente.Text) Then
    MsgBox "Escolha um cliente cadastrado.", vbExclamation, "Atendimento Externo"
    Foco cboCliente
    Exit Function
End If
If Trim$(txtEndereco.Text) = "" Then
    MsgBox "Informe o endere" & ChrW$(231) & "o do atendimento.", vbExclamation, "Atendimento Externo"
    Foco txtEndereco
    Exit Function
End If
If Not IsDate(mskData.Text) Then
    MsgBox "Informe a data agendada (dd/mm/aaaa).", vbExclamation, "Atendimento Externo"
    Foco mskData
    Exit Function
End If
sh = dig(mskHora.ClipText)
If sh = "" Then
    MsgBox "Informe a hora do agendamento.", vbExclamation, "Atendimento Externo"
    Foco mskHora
    Exit Function
End If
If sh <> "" Then
    If Len(sh) <> 4 Then
        MsgBox "Hora incompleta. Use o formato hh:mm (ex.: 08:30).", vbExclamation, "Atendimento Externo"
        Foco mskHora
        Exit Function
    End If
    If Val(Left$(sh, 2)) > 23 Or Val(Right$(sh, 2)) > 59 Then
        MsgBox "Hora inv" & ChrW$(225) & "lida.", vbExclamation, "Atendimento Externo"
        Foco mskHora
        Exit Function
    End If
End If
If cboTecnico.ListIndex < 0 Then
    MsgBox "Escolha o t" & ChrW$(233) & "cnico que far" & ChrW$(225) & " o atendimento.", vbExclamation, "Atendimento Externo"
    Foco cboTecnico
    Exit Function
End If
If Trim$(txtProblema.Text) = "" Then
    MsgBox "Informe o problema relatado.", vbExclamation, "Atendimento Externo"
    Foco txtProblema
    Exit Function
End If
If cboStatus.ListIndex < 0 Then cboStatus.ListIndex = 0
ValidarCampos = True
End Function

Private Sub cmdSalvar_Click()
Dim sSQL As String
Dim sTec As String
Dim sData As String
Dim sHora As String
Dim sAviso As String
Dim sErr As String
Dim r As ADODB.Recordset
Dim vNovo As Boolean

If Not ValidarCampos() Then Exit Sub
ResolverCidade

If chkAvisoTecnico.Value = vbChecked And cboTecnico.ListIndex >= 0 Then
    If Len(CelularTecnico(cboTecnico.ItemData(cboTecnico.ListIndex))) < 10 Then
        If MsgBox("O t" & ChrW$(233) & "cnico escolhido n" & ChrW$(227) & "o tem celular cadastrado: o aviso n" & ChrW$(227) & "o poder" & ChrW$(225) & " ser enviado." & vbCrLf & _
                  "Gravar a visita mesmo assim?", vbQuestion + vbYesNo, "Atendimento Externo") = vbNo Then Exit Sub
    End If
End If

On Error GoTo deuErro

sData = Format(CDate(mskData.Text), "yyyymmdd")
If dig(mskHora.ClipText) = "" Then
    sHora = ""
Else
    sHora = mskHora.Text
End If
If cboTecnico.ListIndex >= 0 Then
    sTec = CStr(cboTecnico.ItemData(cboTecnico.ListIndex))
Else
    sTec = "NULL"
End If
sAviso = IIf(chkAvisoTecnico.Value = vbChecked, "1", "0")

vNovo = (mCodVisita = 0)
If vNovo Then
    Set r = dbData.OpenRecordset("SELECT ISNULL(MAX(CODIGO), 0) + 1 AS n FROM OS_Atendimento_Externo;")
    mCodVisita = r("n")
    If r.State <> 0 Then r.Close
    Set r = Nothing
    sSQL = "INSERT INTO OS_Atendimento_Externo (CODIGO, COD_CLIENTE, LOCAL_DESCRICAO, ENDERECO, NUMERO, COMPLEMENTO, BAIRRO, CIDADE, UF, CEP, " & _
           "REFERENCIA, TELEFONE_CONTATO, DATA_AGENDADA, HORA_AGENDADA, COD_TECNICO, PROBLEMA_RELATADO, STATUS_VISITA, AVISO_TECNICO) VALUES (" & _
           mCodVisita & ", " & CLng(txtCodCliente.Text) & ", " & TxtNulo(cboLocal.Text, 40) & ", " & TxtNulo(txtEndereco.Text, 100) & ", " & _
           TxtNulo(txtNumero.Text, 10) & ", " & TxtNulo(txtComplemento.Text, 60) & ", " & TxtNulo(txtBairro.Text, 60) & ", "
    sSQL = sSQL & TxtNulo(cboCidade.Text, 60) & ", " & TxtNulo(cboEstado.Text, 2) & ", " & TxtNulo(GetCEP(), 10) & ", " & _
           TxtNulo(txtReferencia.Text, 100) & ", " & TxtNulo(GetCel(), 20) & ", '" & sData & "', " & TxtNulo(sHora, 5) & ", " & sTec & ", " & _
           TxtNulo(txtProblema.Text, 500) & ", '" & EA(cboStatus.Text) & "', " & sAviso & ")"
Else
    'se mudou data, hora ou tecnico, o aviso ao tecnico volta a ficar pendente
    sSQL = "UPDATE OS_Atendimento_Externo SET " & _
           "AVISO_ENVIADO = CASE WHEN ISNULL(CONVERT(varchar(8), DATA_AGENDADA, 112), '') <> '" & sData & "' " & _
           "OR ISNULL(HORA_AGENDADA, '') <> '" & sHora & "' OR ISNULL(COD_TECNICO, 0) <> " & IIf(sTec = "NULL", "0", sTec) & _
           " THEN NULL ELSE AVISO_ENVIADO END, " & _
           "COD_CLIENTE = " & CLng(txtCodCliente.Text) & ", LOCAL_DESCRICAO = " & TxtNulo(cboLocal.Text, 40) & _
           ", ENDERECO = " & TxtNulo(txtEndereco.Text, 100) & ", NUMERO = " & TxtNulo(txtNumero.Text, 10) & _
           ", COMPLEMENTO = " & TxtNulo(txtComplemento.Text, 60) & ", BAIRRO = " & TxtNulo(txtBairro.Text, 60) & _
           ", CIDADE = " & TxtNulo(cboCidade.Text, 60) & ", UF = " & TxtNulo(cboEstado.Text, 2) & ", CEP = " & TxtNulo(GetCEP(), 10) & ", "
    sSQL = sSQL & "REFERENCIA = " & TxtNulo(txtReferencia.Text, 100) & ", TELEFONE_CONTATO = " & TxtNulo(GetCel(), 20) & _
           ", DATA_AGENDADA = '" & sData & "', HORA_AGENDADA = " & TxtNulo(sHora, 5) & ", COD_TECNICO = " & sTec & _
           ", PROBLEMA_RELATADO = " & TxtNulo(txtProblema.Text, 500) & ", STATUS_VISITA = '" & EA(cboStatus.Text) & "'" & _
           ", AVISO_TECNICO = " & sAviso & " WHERE CODIGO = " & mCodVisita
End If
dbData.Execute sSQL

MsgBox "Visita " & mCodVisita & " gravada.", vbInformation, "Atendimento Externo"
LimparCampos
Modo False
Exit Sub

deuErro:
sErr = Err.Description
If vNovo Then mCodVisita = 0
MsgBox "Erro ao gravar a visita: " & sErr, vbExclamation, "Atendimento Externo"
End Sub

Private Sub cmdExcluir_Click()
Dim r As ADODB.Recordset
Dim sErr As String
Dim nOS As Long

If mCodVisita = 0 Then Exit Sub

On Error GoTo deuErro
Set r = dbData.OpenRecordset("SELECT COUNT(*) AS n FROM OS_Atendimento_Externo_OS WHERE COD_VISITA = " & mCodVisita & ";")
nOS = CLng(r("n"))
If r.State <> 0 Then r.Close
Set r = Nothing
If nOS > 0 Then
    MsgBox "Esta visita j" & ChrW$(225) & " foi convertida em OS e n" & ChrW$(227) & "o pode ser exclu" & ChrW$(237) & "da." & vbCrLf & _
           "Para encerrar, mude o status para CANCELADA.", vbExclamation, "Atendimento Externo"
    Exit Sub
End If
If MsgBox("Excluir a visita " & mCodVisita & "?", vbQuestion + vbYesNo + vbDefaultButton2, "Atendimento Externo") = vbNo Then Exit Sub

dbData.Execute "DELETE FROM OS_Atendimento_Externo WHERE CODIGO = " & mCodVisita
LimparCampos
Modo False
Exit Sub

deuErro:
sErr = Err.Description
MsgBox "Erro ao excluir: " & sErr, vbExclamation, "Atendimento Externo"
End Sub

'------------------------------------------------------------------ carregar uma visita existente

Private Sub CarregarVisita(ByVal lCod As Long)
Dim r As ADODB.Recordset
Dim sErr As String
Dim sOS As String

On Error GoTo deuErro
Set r = dbData.OpenRecordset("SELECT V.*, (SELECT TOP 1 nome FROM cliente WHERE codigo = V.COD_CLIENTE) AS NOME_CLIENTE " & _
                             "FROM OS_Atendimento_Externo V WHERE V.CODIGO = " & lCod & ";")
If r.EOF Then
    If r.State <> 0 Then r.Close
    Set r = Nothing
    Exit Sub
End If

LimparCampos
mCarregando = True
mCodVisita = lCod
txtCodVisita.Text = CStr(lCod)
txtCodCliente.Text = Nz(r("COD_CLIENTE"))
cboCliente.Text = Nz(r("NOME_CLIENTE"))
SelTexto cboLocal, Nz(r("LOCAL_DESCRICAO"))
txtEndereco.Text = Nz(r("ENDERECO"))
txtNumero.Text = Nz(r("NUMERO"))
txtComplemento.Text = Nz(r("COMPLEMENTO"))
txtBairro.Text = Nz(r("BAIRRO"))
cboEstado.Text = Nz(r("UF"))
cboCidade.Text = Nz(r("CIDADE"))
SetMsk mskCEP, MASC_CEP, Nz(r("CEP"))
txtReferencia.Text = Nz(r("REFERENCIA"))
SetCel Nz(r("TELEFONE_CONTATO"))
If Not IsNull(r("DATA_AGENDADA")) Then SetMsk mskData, MASC_DATA, Format(r("DATA_AGENDADA"), "ddmmyy")
SetMsk mskHora, MASC_HORA, Nz(r("HORA_AGENDADA"))
If Not IsNull(r("COD_TECNICO")) Then SelItemData cboTecnico, CLng(r("COD_TECNICO"))
SelTexto cboStatus, Nz(r("STATUS_VISITA"))
If IsNull(r("AVISO_TECNICO")) Then
    chkAvisoTecnico.Value = vbUnchecked
ElseIf CBool(r("AVISO_TECNICO")) Then
    chkAvisoTecnico.Value = vbChecked
Else
    chkAvisoTecnico.Value = vbUnchecked
End If
txtProblema.Text = Nz(r("PROBLEMA_RELATADO"))
If r.State <> 0 Then r.Close
Set r = Nothing
mCarregando = False
ResolverCidade

'OS geradas a partir desta visita
Set r = dbData.OpenRecordset("SELECT COD_OS FROM OS_Atendimento_Externo_OS WHERE COD_VISITA = " & lCod & " ORDER BY COD_OS;")
Do While Not r.EOF
    sOS = sOS & IIf(sOS = "", "", ", ") & r("COD_OS")
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
If sOS <> "" Then lblOS.Caption = "OS: " & sOS

Modo True
Exit Sub

deuErro:
sErr = Err.Description
mCarregando = False
MsgBox "Erro ao abrir a visita: " & sErr, vbExclamation, "Atendimento Externo"
End Sub

'------------------------------------------------------------------ aba CONSULTA

Private Sub ConfigurarGrid()
Dim i As Long
Dim lSoma As Long

With grdVisitas
    .Rows = 2
    .FixedRows = 1
    .FixedCols = 0
    .Cols = 8
    .FormatString = "^N" & ChrW$(186) & "|^STATUS|^DATA|^HORA|<CLIENTE|<CELULAR|<T" & ChrW$(201) & "CNICO|^OS"
    .ColWidth(0) = 600
    .ColWidth(1) = 1700
    .ColWidth(2) = 1000
    .ColWidth(3) = 650
    .ColWidth(5) = 1450
    .ColWidth(6) = 2000
    .ColWidth(7) = 600
    'CLIENTE ocupa o espaco que sobra (desconta a barra de rolagem)
    For i = 0 To .Cols - 1
        If i <> 4 Then lSoma = lSoma + .ColWidth(i)
    Next i
    .ColWidth(4) = .Width - lSoma - 350
    If .ColWidth(4) < 1500 Then .ColWidth(4) = 1500
    .SelectionMode = flexSelectionByRow
End With
End Sub

Private Function CorStatus(ByVal sStatus As String) As Long
'cores escuras, uma por status
Select Case sStatus
    Case "AGENDADA": CorStatus = RGB(0, 60, 160)
    Case "EM DESLOCAMENTO": CorStatus = RGB(180, 90, 0)
    Case "REALIZADA": CorStatus = RGB(0, 110, 40)
    Case "CANCELADA": CorStatus = RGB(170, 0, 0)
    Case "CONVERTIDA": CorStatus = RGB(100, 40, 140)
    Case Else: CorStatus = RGB(60, 60, 60)
End Select
End Function

Private Sub SSTab1_Click(PreviousTab As Integer)
If mCarregando Then Exit Sub
If SSTab1.Tab = 1 Then FiltrarVisitas
End Sub

Private Sub AplicarPeriodo()
'preenche as datas conforme a opcao marcada (Hoje / Amanha / Semana / Prox. semana); Livre nao mexe nas datas
Dim d As Date
Dim dIni As Date
Dim dFim As Date

d = Date
If optHoje.Value Then
    dIni = d: dFim = d
ElseIf optAmanha.Value Then
    dIni = d + 1: dFim = d + 1
ElseIf optSemana.Value Then
    dIni = d - (Weekday(d, vbMonday) - 1)
    dFim = dIni + 6
ElseIf optProxSemana.Value Then
    dIni = d - (Weekday(d, vbMonday) - 1) + 7
    dFim = dIni + 6
Else
    Exit Sub
End If
SetMsk mskFiltroIni, MASC_DATA, Format(dIni, "ddmmyy")
SetMsk mskFiltroFim, MASC_DATA, Format(dFim, "ddmmyy")
End Sub

Private Sub cboFiltroStatus_Click()
If mCarregando Then Exit Sub
FiltrarVisitas
End Sub

Private Sub cboFiltroTecnico_Click()
If mCarregando Then Exit Sub
FiltrarVisitas
End Sub

Private Sub mskFiltroIni_KeyPress(KeyAscii As Integer)
If mskFiltroIni.Mask = "" Then mskFiltroIni.Mask = MASC_DATA
PeriodoPersonalizado
End Sub

Private Sub mskFiltroFim_KeyPress(KeyAscii As Integer)
If mskFiltroFim.Mask = "" Then mskFiltroFim.Mask = MASC_DATA
PeriodoPersonalizado
End Sub

Private Sub PeriodoPersonalizado()
'o usuario mexeu nas datas: passa para "Livre" sem disparar a consulta
Dim bAnt As Boolean
If optLivre.Value Then Exit Sub
bAnt = mCarregando
mCarregando = True
optLivre.Value = True
mCarregando = bAnt
End Sub

Private Sub ConfigurarFiltros()
'fraCriterios mostra controles diferentes conforme a opcao do fraFiltros; posiciona os que se alternam no mesmo lugar
fraCriterios.Caption = "Critérios"
lblDe.Left = mskFiltroIni.Left
lblAte.Left = mskFiltroFim.Left
lblDe.Top = mskFiltroIni.Top - 240
lblAte.Top = mskFiltroIni.Top - 240
cboMes.Move mskFiltroIni.Left, mskFiltroIni.Top
cboAno.Move mskFiltroFim.Left, mskFiltroFim.Top
cboClienteFiltro.Move mskFiltroIni.Left, mskFiltroIni.Top
LimparMsk mskFiltroIni, MASC_DATA
LimparMsk mskFiltroFim, MASC_DATA
optPeriodo.Value = True
optHoje.Value = True
AplicarPeriodo
MostrarFiltros
End Sub

Private Sub MostrarFiltros()
Dim bPer As Boolean
Dim bMes As Boolean
Dim bCli As Boolean

bPer = optPeriodo.Value
bMes = optMensal.Value
bCli = optCliente.Value

fraCriterios.Visible = Not optTodos.Value
lblDe.Visible = (bPer Or bMes Or bCli)
lblAte.Visible = (bPer Or bMes)
If bMes Then
    lblDe.Caption = "M" & ChrW$(234) & "s:"
    lblAte.Caption = "Ano:"
ElseIf bCli Then
    lblDe.Caption = "Cliente:"
Else
    lblDe.Caption = "De:"
    lblAte.Caption = "At" & ChrW$(233) & ":"
End If
mskFiltroIni.Visible = bPer
mskFiltroFim.Visible = bPer
cmdCalDe.Visible = bPer
cmdCalAte.Visible = bPer
optHoje.Visible = bPer
optAmanha.Visible = bPer
optSemana.Visible = bPer
optProxSemana.Visible = bPer
optLivre.Visible = bPer
cboMes.Visible = bMes
cboAno.Visible = bMes
cboClienteFiltro.Visible = bCli
End Sub

Private Sub optTodos_Click()
If mCarregando Then Exit Sub
MostrarFiltros
FiltrarVisitas
End Sub

Private Sub optMensal_Click()
If mCarregando Then Exit Sub
MostrarFiltros
FiltrarVisitas
End Sub

Private Sub optPeriodo_Click()
If mCarregando Then Exit Sub
MostrarFiltros
FiltrarVisitas
End Sub

Private Sub optCliente_Click()
If mCarregando Then Exit Sub
MostrarFiltros
FiltrarVisitas
End Sub

Private Sub optHoje_Click()
If mCarregando Then Exit Sub
AplicarPeriodo
FiltrarVisitas
End Sub

Private Sub optAmanha_Click()
If mCarregando Then Exit Sub
AplicarPeriodo
FiltrarVisitas
End Sub

Private Sub optSemana_Click()
If mCarregando Then Exit Sub
AplicarPeriodo
FiltrarVisitas
End Sub

Private Sub optProxSemana_Click()
If mCarregando Then Exit Sub
AplicarPeriodo
FiltrarVisitas
End Sub

Private Sub optLivre_Click()
If mCarregando Then Exit Sub
FiltrarVisitas
End Sub

Private Sub cboMes_Click()
If mCarregando Then Exit Sub
FiltrarVisitas
End Sub

Private Sub cboAno_Click()
If mCarregando Then Exit Sub
FiltrarVisitas
End Sub

Private Function EscolherData() As Date
'abre o calendario; devolve 0 se cancelou
Dim varData As Variant
Dim fCal As Calendario

varData = Empty
Set fCal = New Calendario
fCal.Show vbModal
varData = fCal.DateSelected
Unload fCal
Set fCal = Nothing
If IsDate(varData) Then
    If varData <> 0 Then EscolherData = CDate(varData)
End If
End Function

Private Sub cmdCalDe_Click()
Dim d As Date
d = EscolherData()
If d = 0 Then Exit Sub
SetMsk mskFiltroIni, MASC_DATA, Format(d, "ddmmyy")
If Not IsDate(mskFiltroFim.Text) Then
    SetMsk mskFiltroFim, MASC_DATA, Format(d, "ddmmyy")
ElseIf CDate(mskFiltroFim.Text) < d Then
    SetMsk mskFiltroFim, MASC_DATA, Format(d, "ddmmyy")
End If
PeriodoPersonalizado
FiltrarVisitas
End Sub

Private Sub cmdCalAte_Click()
Dim d As Date
d = EscolherData()
If d = 0 Then Exit Sub
SetMsk mskFiltroFim, MASC_DATA, Format(d, "ddmmyy")
If Not IsDate(mskFiltroIni.Text) Then
    SetMsk mskFiltroIni, MASC_DATA, Format(d, "ddmmyy")
ElseIf CDate(mskFiltroIni.Text) > d Then
    SetMsk mskFiltroIni, MASC_DATA, Format(d, "ddmmyy")
End If
PeriodoPersonalizado
FiltrarVisitas
End Sub

Private Sub SelecionarTudo(msk As MaskEdBox)
msk.SelStart = 0
msk.SelLength = Len(msk.Text)
End Sub

Private Sub mskData_GotFocus()
SelecionarTudo mskData
End Sub

Private Sub mskData_LostFocus()
If dig(mskData.ClipText) = "" Then LimparMsk mskData, MASC_DATA
End Sub

Private Sub mskHora_GotFocus()
SelecionarTudo mskHora
End Sub

Private Sub mskHora_LostFocus()
If dig(mskHora.ClipText) = "" Then LimparMsk mskHora, MASC_HORA
End Sub

Private Sub mskCEP_GotFocus()
SelecionarTudo mskCEP
End Sub

Private Sub mskCelular_GotFocus()
SelecionarTudo mskCelular
End Sub

Private Sub mskFiltroIni_GotFocus()
SelecionarTudo mskFiltroIni
End Sub

Private Sub mskFiltroFim_GotFocus()
SelecionarTudo mskFiltroFim
End Sub

Private Sub mskFiltroIni_LostFocus()
If dig(mskFiltroIni.ClipText) = "" Then LimparMsk mskFiltroIni, MASC_DATA
If mCarregando Then Exit Sub
If IsDate(mskFiltroIni.Text) Or dig(mskFiltroIni.ClipText) = "" Then FiltrarVisitas
End Sub

Private Sub mskFiltroFim_LostFocus()
If dig(mskFiltroFim.ClipText) = "" Then LimparMsk mskFiltroFim, MASC_DATA
If mCarregando Then Exit Sub
If IsDate(mskFiltroFim.Text) Or dig(mskFiltroFim.ClipText) = "" Then FiltrarVisitas
End Sub

Private Sub cboClienteFiltro_GotFocus()
Dim r As ADODB.Recordset
Dim sTxt As String

sTxt = cboClienteFiltro.Text
cboClienteFiltro.Clear
Set r = dbData.OpenRecordset("SELECT DISTINCT nome, codigo FROM cliente ORDER BY nome;")
Do While Not r.EOF
    cboClienteFiltro.AddItem r("nome")
    cboClienteFiltro.ItemData(cboClienteFiltro.NewIndex) = r("codigo")
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
cboClienteFiltro.Text = sTxt
cboClienteFiltro.SelStart = 0
cboClienteFiltro.SelLength = Len(cboClienteFiltro.Text)
moCombo.AttachTo cboClienteFiltro
End Sub

Private Sub cboClienteFiltro_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    FiltrarVisitas
    Exit Sub
End If
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cboClienteFiltro_Click()
If mCarregando Then Exit Sub
FiltrarVisitas
End Sub

Private Sub cboClienteFiltro_LostFocus()
If mCarregando Then Exit Sub
FiltrarVisitas
End Sub

Private Sub cmdFiltrar_Click()
FiltrarVisitas
End Sub

Private Function MontarWhereVisitas() As String
'condicao SQL (alias V) conforme os filtros da aba CONSULTA; usada pela lista e pela impressao
Dim dIni As Date
Dim sWhere As String

If optMensal.Value Then
    If cboMes.ListIndex >= 0 And cboAno.ListIndex >= 0 Then
        dIni = DateSerial(CLng(cboAno.Text), cboMes.ItemData(cboMes.ListIndex), 1)
        sWhere = sWhere & " AND V.DATA_AGENDADA >= '" & Format(dIni, "yyyymmdd") & "'" & _
                 " AND V.DATA_AGENDADA < '" & Format(DateAdd("m", 1, dIni), "yyyymmdd") & "'"
    End If
ElseIf optPeriodo.Value Then
    If IsDate(mskFiltroIni.Text) Then sWhere = sWhere & " AND V.DATA_AGENDADA >= '" & Format(CDate(mskFiltroIni.Text), "yyyymmdd") & "'"
    If IsDate(mskFiltroFim.Text) Then sWhere = sWhere & " AND V.DATA_AGENDADA < '" & Format(CDate(mskFiltroFim.Text) + 1, "yyyymmdd") & "'"
ElseIf optCliente.Value Then
    If cboClienteFiltro.ListIndex >= 0 Then
        sWhere = sWhere & " AND V.COD_CLIENTE = " & cboClienteFiltro.ItemData(cboClienteFiltro.ListIndex)
    ElseIf Trim$(cboClienteFiltro.Text) <> "" Then
        sWhere = sWhere & " AND (SELECT TOP 1 nome FROM cliente WHERE codigo = V.COD_CLIENTE) LIKE '" & EA(Trim$(cboClienteFiltro.Text)) & "%'"
    End If
End If
'optTodos: sem filtro de data; so status e tecnico
If cboFiltroStatus.ListIndex > 0 Then sWhere = sWhere & " AND V.STATUS_VISITA = '" & EA(cboFiltroStatus.Text) & "'"
If cboFiltroTecnico.ListIndex > 0 Then sWhere = sWhere & " AND V.COD_TECNICO = " & cboFiltroTecnico.ItemData(cboFiltroTecnico.ListIndex)
MontarWhereVisitas = sWhere
End Function

Private Sub FiltrarVisitas()
Dim r As ADODB.Recordset
Dim dIni As Date
Dim sSQL As String
Dim sWhere As String
Dim i As Long
Dim sErr As String

On Error GoTo deuErro

sWhere = MontarWhereVisitas()

sSQL = "SELECT V.CODIGO, V.DATA_AGENDADA, V.HORA_AGENDADA, " & _
       "(SELECT TOP 1 nome FROM cliente WHERE codigo = V.COD_CLIENTE) AS CLIENTE, V.TELEFONE_CONTATO, " & _
       "ISNULL(V.ENDERECO, '') + CASE WHEN ISNULL(V.NUMERO, '') = '' THEN '' ELSE ', ' + V.NUMERO END AS ENDERECO, V.CIDADE, " & _
       "(SELECT TOP 1 nome FROM funcionario WHERE codigo = V.COD_TECNICO) AS TECNICO, V.STATUS_VISITA, " & _
       "(SELECT COUNT(*) FROM OS_Atendimento_Externo_OS WHERE COD_VISITA = V.CODIGO) AS QTD_OS " & _
       "FROM OS_Atendimento_Externo V WHERE 1 = 1" & sWhere & " ORDER BY V.DATA_AGENDADA, V.HORA_AGENDADA, V.CODIGO;"
Set r = dbData.OpenRecordset(sSQL)

grdVisitas.Redraw = False
grdVisitas.Rows = 2
For i = 0 To grdVisitas.Cols - 1
    grdVisitas.TextMatrix(1, i) = ""
Next i
grdVisitas.Row = 1
grdVisitas.Col = 1
grdVisitas.CellForeColor = vbBlack
grdVisitas.CellFontBold = False
i = 0
Do While Not r.EOF
    i = i + 1
    If i + 1 > grdVisitas.Rows Then grdVisitas.Rows = i + 1
    grdVisitas.TextMatrix(i, 0) = Nz(r("CODIGO"))
    grdVisitas.TextMatrix(i, 1) = Nz(r("STATUS_VISITA"))
    If Not IsNull(r("DATA_AGENDADA")) Then grdVisitas.TextMatrix(i, 2) = Format(r("DATA_AGENDADA"), "dd/mm/yy")
    grdVisitas.TextMatrix(i, 3) = Nz(r("HORA_AGENDADA"))
    grdVisitas.TextMatrix(i, 4) = Nz(r("CLIENTE"))
    grdVisitas.TextMatrix(i, 5) = Nz(r("TELEFONE_CONTATO"))
    grdVisitas.TextMatrix(i, 6) = Nz(r("TECNICO"))
    grdVisitas.TextMatrix(i, 7) = IIf(CLng(r("QTD_OS")) > 0, CStr(r("QTD_OS")), "")
    grdVisitas.Row = i
    grdVisitas.Col = 1
    grdVisitas.CellForeColor = CorStatus(Nz(r("STATUS_VISITA")))
    grdVisitas.CellFontBold = True
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
grdVisitas.Redraw = True
lblQtdVisitas.Caption = i & " visita(s)"
Exit Sub

deuErro:
sErr = Err.Description
grdVisitas.Redraw = True
MsgBox "Erro ao consultar as visitas: " & sErr, vbExclamation, "Atendimento Externo"
End Sub

Private Sub cmdConverter_Click()
SolicitarOS False
End Sub

Private Sub cmdAddOS_Click()
SolicitarOS True
End Sub

Private Sub SolicitarOS(ByVal bAdicional As Boolean)
'Converter em OS (visita ainda sem OS) / Adicionar OS (visita que ja tem OS, ex.: mais um equipamento ou engano).
'A agenda fecha e a tela de OS abre uma OS nova com cliente e problema da visita; o vinculo so e gravado quando a OS for salva.
Dim r As ADODB.Recordset
Dim lCod As Long
Dim lCli As Long
Dim lTec As Long
Dim nOS As Long
Dim sStatus As String
Dim sProb As String
Dim sNome As String
Dim sErr As String

On Error GoTo deuErro

If grdVisitas.Row < 1 Then
    MsgBox "Selecione uma visita na lista.", vbInformation, "Atendimento Externo"
    Exit Sub
End If
If Not IsNumeric(grdVisitas.TextMatrix(grdVisitas.Row, 0)) Then
    MsgBox "Selecione uma visita na lista.", vbInformation, "Atendimento Externo"
    Exit Sub
End If
lCod = CLng(grdVisitas.TextMatrix(grdVisitas.Row, 0))

Set r = dbData.OpenRecordset("SELECT V.COD_CLIENTE, V.COD_TECNICO, V.PROBLEMA_RELATADO, V.STATUS_VISITA, " & _
        "(SELECT TOP 1 nome FROM cliente WHERE codigo = V.COD_CLIENTE) AS NOME_CLIENTE, " & _
        "(SELECT COUNT(*) FROM OS_Atendimento_Externo_OS WHERE COD_VISITA = V.CODIGO) AS QTD_OS " & _
        "FROM OS_Atendimento_Externo V WHERE V.CODIGO = " & lCod & ";")
If r.EOF Then
    If r.State <> 0 Then r.Close
    Set r = Nothing
    MsgBox "Visita n" & ChrW$(227) & "o encontrada.", vbExclamation, "Atendimento Externo"
    Exit Sub
End If
lCli = Val(Nz(r("COD_CLIENTE")))
lTec = Val(Nz(r("COD_TECNICO")))
sProb = Nz(r("PROBLEMA_RELATADO"))
sStatus = Nz(r("STATUS_VISITA"))
sNome = Nz(r("NOME_CLIENTE"))
nOS = Val(Nz(r("QTD_OS")))
If r.State <> 0 Then r.Close
Set r = Nothing

If lCli = 0 Then
    MsgBox "Esta visita n" & ChrW$(227) & "o tem cliente cadastrado. Abra a visita e escolha o cliente antes de gerar a OS.", vbInformation, "Atendimento Externo"
    Exit Sub
End If
If sStatus = "CANCELADA" Then
    MsgBox "Esta visita est" & ChrW$(225) & " cancelada.", vbInformation, "Atendimento Externo"
    Exit Sub
End If
If Not bAdicional And nOS > 0 Then
    MsgBox "Esta visita j" & ChrW$(225) & " tem OS. Para gerar outra OS use o bot" & ChrW$(227) & "o ""Adicionar OS"".", vbInformation, "Atendimento Externo"
    Exit Sub
End If
If bAdicional And nOS = 0 Then
    MsgBox "Esta visita ainda n" & ChrW$(227) & "o tem OS. Use o bot" & ChrW$(227) & "o ""Converter em OS"".", vbInformation, "Atendimento Externo"
    Exit Sub
End If
If Trim$(OS_Recapadora.txtCodOS.Text) <> "" Then
    MsgBox "H" & ChrW$(225) & " uma OS em andamento na tela de OS. Conclua ou cancele essa OS antes.", vbInformation, "Atendimento Externo"
    Exit Sub
End If

If MsgBox(IIf(bAdicional, "Adicionar mais uma OS " & ChrW$(224) & " visita ", "Converter a visita ") & lCod & " (" & sNome & ") em OS?", vbQuestion + vbYesNo, "Atendimento Externo") = vbNo Then Exit Sub

OS_Recapadora.vVisitaConv = lCod
OS_Recapadora.vClienteConv = lCli
OS_Recapadora.vTecnicoConv = lTec
OS_Recapadora.vProblemaConv = sProb
Unload Me
OS_Recapadora.IniciarOSDaVisita
Exit Sub

deuErro:
sErr = Err.Description
MsgBox "Erro ao converter a visita: " & sErr, vbExclamation, "Atendimento Externo"
End Sub

Private Sub txtProblema_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtBairro_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtComplemento_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub txtEndereco_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub

Private Sub cmdCadastroFunc_Click()
'abre o cadastro de funcionarios (tecnicos); ao voltar, recarrega as listas de tecnico mantendo a escolha
Dim r As ADODB.Recordset
Dim lTec As Long
Dim lFil As Long
Dim bAnt As Boolean

If cboTecnico.ListIndex >= 0 Then lTec = cboTecnico.ItemData(cboTecnico.ListIndex)
If cboFiltroTecnico.ListIndex >= 0 Then lFil = cboFiltroTecnico.ItemData(cboFiltroTecnico.ListIndex)

Load Funcionario_Cadastro
If lTec > 0 Then Funcionario_Cadastro.PosicionarFuncionario lTec
Funcionario_Cadastro.Show vbModal

bAnt = mCarregando
mCarregando = True
cboTecnico.Clear
cboFiltroTecnico.Clear
cboFiltroTecnico.AddItem "TODOS"
cboFiltroTecnico.ItemData(cboFiltroTecnico.NewIndex) = 0
Set r = dbData.OpenRecordset("SELECT DISTINCT nome, codigo FROM funcionario ORDER BY nome;")
Do While Not r.EOF
    cboTecnico.AddItem r("nome")
    cboTecnico.ItemData(cboTecnico.NewIndex) = r("codigo")
    cboFiltroTecnico.AddItem r("nome")
    cboFiltroTecnico.ItemData(cboFiltroTecnico.NewIndex) = r("codigo")
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing
If lTec > 0 Then SelItemData cboTecnico, lTec
SelItemData cboFiltroTecnico, lFil
If cboFiltroTecnico.ListIndex < 0 Then cboFiltroTecnico.ListIndex = 0
mCarregando = bAnt
End Sub

Private Sub cmdEnviarDia_Click()
'envia pelo WhatsApp, para cada técnico, a lista das visitas de HOJE (AGENDADA / EM DESLOCAMENTO) dele
Dim r As ADODB.Recordset
Dim cCel As Collection
Dim cNom As Collection
Dim cTxt As Collection
Dim cQtd As Collection
Dim lTec As Long
Dim lAnt As Long
Dim sCel As String
Dim sTxt As String
Dim sEnd As String
Dim sMsg As String
Dim sSemCel As String
Dim sFalha As String
Dim nQtd As Long
Dim nOk As Long
Dim nTot As Long
Dim i As Long
Dim sErr As String
Dim sNomeTec As String

On Error GoTo deuErro

Set r = dbData.OpenRecordset("SELECT V.CODIGO, V.COD_TECNICO, V.HORA_AGENDADA, V.TELEFONE_CONTATO, V.LOCAL_DESCRICAO, V.ENDERECO, V.NUMERO, V.COMPLEMENTO, " & _
        "V.BAIRRO, V.CIDADE, V.REFERENCIA, V.PROBLEMA_RELATADO, " & _
        "(SELECT TOP 1 nome FROM cliente WHERE codigo = V.COD_CLIENTE) AS CLIENTE, " & _
        "(SELECT TOP 1 nome FROM funcionario WHERE codigo = V.COD_TECNICO) AS TECNICO, " & _
        "(SELECT TOP 1 CELULAR FROM funcionario WHERE codigo = V.COD_TECNICO) AS CEL_TEC " & _
        "FROM OS_Atendimento_Externo V WHERE V.STATUS_VISITA IN ('AGENDADA', 'EM DESLOCAMENTO') AND V.COD_TECNICO IS NOT NULL " & _
        "AND V.DATA_AGENDADA >= '" & Format(Date, "yyyymmdd") & "' AND V.DATA_AGENDADA < '" & Format(Date + 1, "yyyymmdd") & "' " & _
        "ORDER BY V.COD_TECNICO, V.HORA_AGENDADA, V.CODIGO;")

Set cCel = New Collection
Set cNom = New Collection
Set cTxt = New Collection
Set cQtd = New Collection
lAnt = -1
Do While Not r.EOF
    lTec = CLng(r("COD_TECNICO"))
    If lTec <> lAnt Then
        If lAnt <> -1 Then GoSub Fecha
        lAnt = lTec
        sCel = PDFZap_Digitos(Nz(r("CEL_TEC")))
        sTxt = "*SUAS VISITAS DE HOJE (" & Format(Date, "dd/mm/yyyy") & ")*" & vbLf
        nQtd = 0
    End If
    sEnd = Nz(r("ENDERECO"))
    If Nz(r("NUMERO")) <> "" Then sEnd = sEnd & ", " & Nz(r("NUMERO"))
    If Nz(r("COMPLEMENTO")) <> "" Then sEnd = sEnd & " - " & Nz(r("COMPLEMENTO"))
    If Nz(r("BAIRRO")) <> "" Then sEnd = sEnd & " - " & Nz(r("BAIRRO"))
    If Nz(r("CIDADE")) <> "" Then sEnd = sEnd & " - " & Nz(r("CIDADE"))
    nQtd = nQtd + 1
    sTxt = sTxt & vbLf & "*" & Nz(r("HORA_AGENDADA")) & " - " & Nz(r("CLIENTE")) & "*" & vbLf
    If Nz(r("TELEFONE_CONTATO")) <> "" Then sTxt = sTxt & "Celular: " & Nz(r("TELEFONE_CONTATO")) & vbLf
    sTxt = sTxt & "Endereço: " & sEnd & vbLf
    If Nz(r("REFERENCIA")) <> "" Then sTxt = sTxt & "Referência: " & Nz(r("REFERENCIA")) & vbLf
    If Nz(r("PROBLEMA_RELATADO")) <> "" Then sTxt = sTxt & "Problema: " & Nz(r("PROBLEMA_RELATADO")) & vbLf
    sNomeTec = Nz(r("TECNICO"))
    r.MoveNext
Loop
If lAnt <> -1 Then GoSub Fecha
If r.State <> 0 Then r.Close
Set r = Nothing

If cCel.Count = 0 And sSemCel = "" Then
    MsgBox "Não há visitas agendadas para hoje com técnico definido.", vbInformation, "Atendimento Externo"
    Exit Sub
End If
nTot = cCel.Count
If nTot > 0 Then
    If MsgBox("Enviar pelo WhatsApp a lista de hoje para " & nTot & " técnico(s)?", vbQuestion + vbYesNo, "Atendimento Externo") = vbNo Then Exit Sub
    Screen.MousePointer = vbHourglass
    For i = 1 To nTot
        If ZapOnlineEnviar(cCel(i), cTxt(i), "", sMsg) Then
            nOk = nOk + 1
        Else
            sFalha = sFalha & vbCr & cNom(i) & ": " & sMsg
        End If
    Next i
    Screen.MousePointer = vbDefault
End If
sMsg = nOk & " técnico(s) avisado(s) de " & nTot & "."
If sSemCel <> "" Then sMsg = sMsg & vbCr & vbCr & "Sem celular válido no cadastro:" & sSemCel
If sFalha <> "" Then sMsg = sMsg & vbCr & vbCr & "Falha no envio:" & sFalha
MsgBox sMsg, IIf(sFalha <> "" Or sSemCel <> "", vbExclamation, vbInformation), "Atendimento Externo"
Exit Sub

Fecha:
If Len(sCel) >= 10 Then
    cCel.Add sCel
    cNom.Add sNomeTec
    cTxt.Add sTxt
Else
    sSemCel = sSemCel & vbCr & sNomeTec
End If
Return

deuErro:
sErr = Err.Description
Screen.MousePointer = vbDefault
MsgBox "Erro ao enviar as visitas: " & sErr, vbExclamation, "Atendimento Externo"
End Sub

Private Sub cmdImprimir_Click()
'imprime a agenda (um bloco por visita) com os mesmos filtros da lista
Dim r As ADODB.Recordset
Dim oIni As ini
Dim sSQL As String
Dim sImp As String
Dim sPer As String
Dim sLinha As String
Dim sTmp As String
Dim sErr As String
Dim nVis As Long

On Error GoTo deuErro

If optTodos.Value Then
    sPer = "Todas as datas"
ElseIf optMensal.Value Then
    sPer = cboMes.Text & "/" & cboAno.Text
ElseIf optPeriodo.Value Then
    sPer = mskFiltroIni.Text & " a " & mskFiltroFim.Text
Else
    sPer = "Cliente: " & cboClienteFiltro.Text
End If

sSQL = "SELECT V.CODIGO, V.DATA_AGENDADA, V.HORA_AGENDADA, V.STATUS_VISITA, V.TELEFONE_CONTATO, V.LOCAL_DESCRICAO, " & _
       "V.ENDERECO, V.NUMERO, V.COMPLEMENTO, V.BAIRRO, V.CIDADE, V.UF, V.CEP, V.REFERENCIA, V.PROBLEMA_RELATADO, " & _
       "(SELECT TOP 1 nome FROM cliente WHERE codigo = V.COD_CLIENTE) AS CLIENTE, " & _
       "(SELECT TOP 1 nome FROM funcionario WHERE codigo = V.COD_TECNICO) AS TECNICO " & _
       "FROM OS_Atendimento_Externo V WHERE 1 = 1" & MontarWhereVisitas() & " ORDER BY V.DATA_AGENDADA, V.HORA_AGENDADA, V.CODIGO;"
Set r = dbData.OpenRecordset(sSQL)

REL_OS_Visitas.LimparParagrafos
Do While Not r.EOF
    nVis = nVis + 1
    'espaco acima do titulo; o ReportX calcula a altura de cada linha com a fonte da linha anterior, por isso este espacador pequeno controla tambem a distancia titulo -> tecnico
    REL_OS_Visitas.AdicionarParagrafo " ", False, 2.5
    sLinha = ""
    If Not IsNull(r("DATA_AGENDADA")) Then sLinha = Format(r("DATA_AGENDADA"), "dd/mm/yy") & "  "
    If Nz(r("HORA_AGENDADA")) <> "" Then sLinha = sLinha & Nz(r("HORA_AGENDADA")) & "  -  "
    sLinha = sLinha & Nz(r("CLIENTE")) & "     (Visita N" & ChrW$(186) & " " & Nz(r("CODIGO")) & " - " & Nz(r("STATUS_VISITA")) & ")"
    REL_OS_Visitas.AdicionarParagrafo sLinha, True, 9.5
    REL_OS_Visitas.AdicionarParagrafo " ", False, 4

    sLinha = "T" & ChrW$(233) & "cnico: " & IIf(Nz(r("TECNICO")) = "", "N" & ChrW$(195) & "O DEFINIDO", Nz(r("TECNICO")))
    If Nz(r("TELEFONE_CONTATO")) <> "" Then sLinha = sLinha & "          Celular: " & Nz(r("TELEFONE_CONTATO"))
    REL_OS_Visitas.AdicionarParagrafo sLinha
    REL_OS_Visitas.AdicionarParagrafo " ", False, 4

    sLinha = "Endere" & ChrW$(231) & "o: " & Nz(r("ENDERECO"))
    If Nz(r("NUMERO")) <> "" Then sLinha = sLinha & ", " & Nz(r("NUMERO"))
    If Nz(r("COMPLEMENTO")) <> "" Then sLinha = sLinha & " - " & Nz(r("COMPLEMENTO"))
    If Nz(r("BAIRRO")) <> "" Then sLinha = sLinha & " - " & Nz(r("BAIRRO"))
    sTmp = Nz(r("CIDADE"))
    If Nz(r("UF")) <> "" Then sTmp = sTmp & "/" & Nz(r("UF"))
    If sTmp <> "" Then sLinha = sLinha & " - " & sTmp
    If Nz(r("LOCAL_DESCRICAO")) <> "" Then sLinha = "Local: " & Nz(r("LOCAL_DESCRICAO")) & "     " & sLinha
    REL_OS_Visitas.AdicionarParagrafo sLinha
    REL_OS_Visitas.AdicionarParagrafo " ", False, 4

    If Nz(r("REFERENCIA")) <> "" Then
        REL_OS_Visitas.AdicionarParagrafo "Refer" & ChrW$(234) & "ncia: " & Nz(r("REFERENCIA"))
        REL_OS_Visitas.AdicionarParagrafo " ", False, 4
    End If
    If Nz(r("PROBLEMA_RELATADO")) <> "" Then
        REL_OS_Visitas.AdicionarParagrafo "Problema relatado: " & Nz(r("PROBLEMA_RELATADO"))
        REL_OS_Visitas.AdicionarParagrafo " ", False, 4
    End If
    REL_OS_Visitas.AdicionarParagrafo " ", False, 6

    REL_OS_Visitas.AdicionarParagrafo "Anota" & ChrW$(231) & ChrW$(245) & "es do t" & ChrW$(233) & "cnico (equipamentos / feedback):"
    REL_OS_Visitas.AdicionarParagrafo " ", False, 12
    REL_OS_Visitas.AdicionarParagrafo String$(114, "_")
    REL_OS_Visitas.AdicionarParagrafo " ", False, 12
    REL_OS_Visitas.AdicionarParagrafo String$(114, "_")
    r.MoveNext
Loop
If r.State <> 0 Then r.Close
Set r = Nothing

If nVis = 0 Then
    MsgBox "N" & ChrW$(227) & "o h" & ChrW$(225) & " visitas para imprimir com este filtro.", vbInformation, "Atendimento Externo"
    Exit Sub
End If

Set oIni = New ini
oIni.arquivo = appPathApp & "config.ini"
sImp = oIni.LerTexto("IMPRESSORA_NORMAL", "impressora")
Set oIni = Nothing

REL_OS_Visitas.txtFiltro.Caption = "Per" & ChrW$(237) & "odo: " & sPer & "   |   Status: " & cboFiltroStatus.Text & "   |   T" & ChrW$(233) & "cnico: " & cboFiltroTecnico.Text & "   |   " & nVis & " visita(s)"
REL_OS_Visitas.txtEmitido.Caption = Format(Now, "dd/mm/yy hh:mm")
REL_OS_Visitas.ReportMain1.NumeroRegistros = REL_OS_Visitas.ContagemParagrafos
REL_OS_Visitas.ReportMain1.NomeImpressora = sImp
REL_OS_Visitas.ReportMain1.Visualizar = True
REL_OS_Visitas.ReportMain1.Ativar
Unload REL_OS_Visitas
Exit Sub

deuErro:
sErr = Err.Description
MsgBox "Erro ao imprimir a agenda: " & sErr, vbExclamation, "Atendimento Externo"
End Sub

Private Sub grdVisitas_DblClick()
Dim sCod As String
If grdVisitas.Row < 1 Then Exit Sub
sCod = grdVisitas.TextMatrix(grdVisitas.Row, 0)
If Not IsNumeric(sCod) Then Exit Sub
CarregarVisita CLng(sCod)
SSTab1.Tab = 0
End Sub
