VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Begin VB.Form Produtos_AjustoPreco 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "AJUSTE DE PREÇOS"
   ClientHeight    =   4995
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   11265
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4995
   ScaleWidth      =   11265
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame frmProduto 
      Caption         =   "Produto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2415
      Left            =   60
      TabIndex        =   28
      Top             =   60
      Width           =   11175
      Begin VB.Frame Frame5 
         Caption         =   "ÚLTIMO PREÇO"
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
         Height          =   1395
         Left            =   120
         TabIndex        =   37
         Top             =   960
         Width           =   10995
         Begin VB.Frame Frame12 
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
            Left            =   9600
            TabIndex        =   65
            Top             =   300
            Width           =   1305
            Begin VB.TextBox txtValorCXAnt 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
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
               TabIndex        =   66
               Top             =   480
               Width           =   1155
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Left            =   60
               TabIndex        =   67
               Top             =   240
               Width           =   360
            End
         End
         Begin VB.Frame Frame10 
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
            TabIndex        =   58
            Top             =   300
            Width           =   1575
            Begin VB.TextBox txtCustoAnt 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   60
               Locked          =   -1  'True
               TabIndex        =   59
               TabStop         =   0   'False
               Top             =   480
               Width           =   1275
            End
            Begin ChamaleonBtn.chameleonButton cmdRepetirLucro 
               Height          =   315
               Left            =   1320
               TabIndex        =   62
               Top             =   180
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
               MICON           =   "Produtos_AjustoPreco.frx":0000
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
               Caption         =   "Último Vlr Custo"
               Height          =   195
               Left            =   60
               TabIndex        =   60
               Top             =   240
               Width           =   1110
            End
         End
         Begin VB.Frame Frame9 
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
            Left            =   7620
            TabIndex        =   53
            Top             =   300
            Width           =   1935
            Begin VB.TextBox txtMargemAPant 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   60
               Locked          =   -1  'True
               TabIndex        =   55
               TabStop         =   0   'False
               Top             =   480
               Width           =   780
            End
            Begin VB.TextBox txtValorAPant 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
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
               Left            =   900
               Locked          =   -1  'True
               TabIndex        =   54
               TabStop         =   0   'False
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Margem %"
               Height          =   195
               Left            =   60
               TabIndex        =   57
               Top             =   240
               Width           =   735
            End
            Begin VB.Label Label11 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Left            =   960
               TabIndex        =   56
               Top             =   240
               Width           =   360
            End
         End
         Begin VB.Frame Frame8 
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
            Left            =   5640
            TabIndex        =   48
            Top             =   300
            Width           =   1935
            Begin VB.TextBox txtValorAVant 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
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
               Left            =   900
               Locked          =   -1  'True
               TabIndex        =   50
               TabStop         =   0   'False
               Top             =   480
               Width           =   975
            End
            Begin VB.TextBox txtMargemAVant 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   60
               Locked          =   -1  'True
               TabIndex        =   49
               TabStop         =   0   'False
               Top             =   480
               Width           =   780
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Left            =   960
               TabIndex        =   52
               Top             =   240
               Width           =   360
            End
            Begin VB.Label Label9 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Margem %"
               Height          =   195
               Left            =   60
               TabIndex        =   51
               Top             =   240
               Width           =   735
            End
         End
         Begin VB.Frame Frame7 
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
            Left            =   3660
            TabIndex        =   43
            Top             =   300
            Width           =   1935
            Begin VB.TextBox txtMargemVPant 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   60
               Locked          =   -1  'True
               TabIndex        =   45
               TabStop         =   0   'False
               Top             =   480
               Width           =   780
            End
            Begin VB.TextBox txtValorVPant 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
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
               Left            =   900
               Locked          =   -1  'True
               TabIndex        =   44
               TabStop         =   0   'False
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label8 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Margem %"
               Height          =   195
               Left            =   60
               TabIndex        =   47
               Top             =   240
               Width           =   735
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Left            =   960
               TabIndex        =   46
               Top             =   240
               Width           =   360
            End
         End
         Begin VB.Frame Frame6 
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
            Left            =   1680
            TabIndex        =   38
            Top             =   300
            Width           =   1935
            Begin VB.TextBox txtValorVVant 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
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
               Left            =   900
               Locked          =   -1  'True
               TabIndex        =   40
               TabStop         =   0   'False
               Top             =   480
               Width           =   975
            End
            Begin VB.TextBox txtMargemVVAnt 
               Alignment       =   1  'Right Justify
               Appearance      =   0  'Flat
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   60
               Locked          =   -1  'True
               TabIndex        =   39
               TabStop         =   0   'False
               Top             =   480
               Width           =   780
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Valor"
               Height          =   195
               Left            =   960
               TabIndex        =   42
               Top             =   240
               Width           =   360
            End
            Begin VB.Label Label5 
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "Margem %"
               Height          =   195
               Left            =   60
               TabIndex        =   41
               Top             =   240
               Width           =   735
            End
         End
      End
      Begin VB.TextBox txtQuant 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   9960
         Locked          =   -1  'True
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox txtFabricante 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   7920
         Locked          =   -1  'True
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   480
         Width           =   1995
      End
      Begin VB.TextBox txtCodProduto 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   480
         Width           =   1095
      End
      Begin VB.TextBox txtDescricao 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         Height          =   315
         Left            =   1260
         Locked          =   -1  'True
         MaxLength       =   90
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   480
         Width           =   6615
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Quant. Atual"
         Height          =   195
         Left            =   9960
         TabIndex        =   36
         Top             =   240
         Width           =   885
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fabricante"
         Height          =   195
         Left            =   7920
         TabIndex        =   34
         Top             =   240
         Width           =   750
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cód."
         Height          =   195
         Left            =   120
         TabIndex        =   32
         Top             =   240
         Width           =   330
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         Height          =   195
         Left            =   1260
         TabIndex        =   30
         Top             =   240
         Width           =   720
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
      Height          =   1635
      Left            =   60
      TabIndex        =   12
      Top             =   2580
      Width           =   11175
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
         Left            =   9780
         TabIndex        =   63
         Top             =   300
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
            TabIndex        =   9
            Top             =   480
            Width           =   1155
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor"
            Height          =   195
            Left            =   60
            TabIndex        =   64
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
         Left            =   1560
         TabIndex        =   24
         Top             =   300
         Width           =   2235
         Begin VB.TextBox txtMargemVV 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   90
            TabIndex        =   1
            Top             =   480
            Width           =   780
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
            Left            =   900
            TabIndex        =   2
            Top             =   480
            Width           =   975
         End
         Begin ChamaleonBtn.chameleonButton cmdRepetir 
            Height          =   315
            Left            =   1920
            TabIndex        =   61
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
            MICON           =   "Produtos_AjustoPreco.frx":001C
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
            Caption         =   "Margem %"
            Height          =   195
            Left            =   90
            TabIndex        =   26
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor"
            Height          =   195
            Left            =   960
            TabIndex        =   25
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
         Left            =   3840
         TabIndex        =   21
         Top             =   300
         Width           =   1950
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
            Left            =   900
            TabIndex        =   4
            Top             =   480
            Width           =   975
         End
         Begin VB.TextBox txtMargemVP 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   90
            TabIndex        =   3
            Top             =   480
            Width           =   780
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor"
            Height          =   195
            Left            =   960
            TabIndex        =   23
            Top             =   240
            Width           =   360
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Margem %"
            Height          =   195
            Left            =   90
            TabIndex        =   22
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
         Left            =   5820
         TabIndex        =   18
         Top             =   300
         Width           =   1950
         Begin VB.TextBox txtMargemAV 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   90
            TabIndex        =   5
            Top             =   480
            Width           =   780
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
            Left            =   900
            TabIndex        =   6
            Top             =   480
            Width           =   975
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Margem %"
            Height          =   195
            Left            =   90
            TabIndex        =   20
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor"
            Height          =   195
            Left            =   960
            TabIndex        =   19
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
         Left            =   7800
         TabIndex        =   15
         Top             =   300
         Width           =   1950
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
            Left            =   900
            TabIndex        =   8
            Top             =   480
            Width           =   975
         End
         Begin VB.TextBox txtMargemAP 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   90
            TabIndex        =   7
            Top             =   480
            Width           =   780
         End
         Begin VB.Label Label24 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Valor"
            Height          =   195
            Left            =   960
            TabIndex        =   17
            Top             =   240
            Width           =   360
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Margem %"
            Height          =   195
            Left            =   90
            TabIndex        =   16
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
         Left            =   120
         TabIndex        =   13
         Top             =   300
         Width           =   1395
         Begin VB.TextBox txtCusto 
            Alignment       =   1  'Right Justify
            Height          =   315
            Left            =   60
            TabIndex        =   0
            Top             =   480
            Width           =   1275
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Último Vlr Custo"
            Height          =   195
            Left            =   120
            TabIndex        =   14
            Top             =   240
            Width           =   1110
         End
      End
      Begin VB.Label lblAviso 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Pressione [ F2 ]  para obter o lucro estimado"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   315
         Left            =   1980
         TabIndex        =   27
         Top             =   1200
         Visible         =   0   'False
         Width           =   3300
         WordWrap        =   -1  'True
      End
   End
   Begin ChamaleonBtn.chameleonButton cmdSalvar 
      Height          =   615
      Left            =   60
      TabIndex        =   10
      Top             =   4260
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
      MICON           =   "Produtos_AjustoPreco.frx":0038
      PICN            =   "Produtos_AjustoPreco.frx":0054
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
      Left            =   9060
      TabIndex        =   11
      Top             =   4260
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
      MICON           =   "Produtos_AjustoPreco.frx":1DE6
      PICN            =   "Produtos_AjustoPreco.frx":1E02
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
Attribute VB_Name = "Produtos_AjustoPreco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sSQL As String
Dim r As ADODB.Recordset
Public Salvou As Boolean          'True quando o custo foi gravado no modo somente custo
Dim mbSomenteCusto As Boolean     'modo do Inventario: so o CUSTO e editavel
Dim mlCodPreco As Long            'registro de Produtos_Precos (o ultimo do produto) que tem o custo alterado
Private Sub LimparObjetos_Produtos()
txtDescricao.Text = ""
txtFabricante.Text = ""
txtQuant.Text = ""
txtMargemVV.Text = ""
txtMargemVP.Text = ""
txtMargemAV.Text = ""
txtMargemAP.Text = ""
txtValorVV.Text = ""
txtValorVP.Text = ""
txtValorAV.Text = ""
txtValorAP.Text = ""
txtValorCX.Text = ""
txtCusto.Text = ""
txtMargemVVAnt.Text = ""
txtMargemVPant.Text = ""
txtMargemAVant.Text = ""
txtMargemAPant.Text = ""
txtValorVVant.Text = ""
txtValorVPant.Text = ""
txtValorAVant.Text = ""
txtValorAPant.Text = ""
txtValorCXAnt.Text = ""
txtCustoAnt.Text = ""
End Sub
Private Sub MostrarDados_Produto(rTabela As ADODB.Recordset)
txtDescricao.Text = ValidateNull(rTabela("descricao"))
txtFabricante.Text = ValidateNull(rTabela("fabricante"))
txtQuant.Text = ValidateNull(rTabela("quant_estoque"))
End Sub

Private Sub MostrarObjetosPrecos()
Dim sSQL As String
Dim r As ADODB.Recordset

If txtCodProduto.Text = "" Then Exit Sub

sSQL = "SELECT TOP 1 * FROM Produtos_Precos WHERE (COD_PRODUTO = " & txtCodProduto.Text & ") order by CODIGO desc;"
Set r = dbData.OpenRecordset(sSQL)

If Not r.EOF Then
    txtCustoAnt.Text = Format$(r("CUSTO"), ocMONEY)
    txtValorVVant.Text = Format$(r("VALOR_VV"), ocMONEY)
    txtValorVPant.Text = Format$(r("VALOR_VP"), ocMONEY)
    txtValorAVant.Text = Format$(r("VALOR_AV"), ocMONEY)
    txtValorAPant.Text = Format$(r("VALOR_AP"), ocMONEY)
    If IsNull(r("VALOR_CX")) Then txtValorCXAnt.Text = Format$(0, ocMONEY) Else txtValorCXAnt.Text = Format$(r("VALOR_CX"), ocMONEY)
    txtMargemVVAnt.Text = FormatNumber(r("MARGEM_VV"), 2) & "%"
    txtMargemVPant.Text = FormatNumber(r("MARGEM_VP"), 2) & "%"
    txtMargemAVant.Text = FormatNumber(r("MARGEM_AV"), 2) & "%"
    txtMargemAPant.Text = FormatNumber(r("MARGEM_AP"), 2) & "%"
End If
If r.State <> 0 Then r.Close
Set r = Nothing
End Sub



'Modo usado pelo Inventario: carrega o ultimo registro de Produtos_Precos do produto e deixa so o CUSTO editavel
Public Function PrepararSomenteCusto(ByVal lCodigo As Long) As Boolean
Dim rP As ADODB.Recordset

Set rP = dbData.OpenRecordset("SELECT TOP 1 * FROM Produtos_Precos WHERE (COD_PRODUTO = " & lCodigo & ") ORDER BY CODIGO DESC;")
If rP.EOF Then
   If rP.State <> 0 Then rP.Close
   Set rP = Nothing
   MsgBox "Este produto não tem custo cadastrado (Produtos_Precos).", vbExclamation
   Exit Function
End If

mbSomenteCusto = True
Salvou = False
mlCodPreco = rP("CODIGO")

txtCodProduto.Text = lCodigo     'carrega descricao e os valores anteriores
txtCusto.Text = FormatNumber(ValidateNull(rP("CUSTO")), 2)
txtMargemVV.Text = FormatNumber(ValidateNull(rP("MARGEM_VV")), 2) & "%"
txtMargemVP.Text = FormatNumber(ValidateNull(rP("MARGEM_VP")), 2) & "%"
txtMargemAV.Text = FormatNumber(ValidateNull(rP("MARGEM_AV")), 2) & "%"
txtMargemAP.Text = FormatNumber(ValidateNull(rP("MARGEM_AP")), 2) & "%"
txtValorVV.Text = Format$(ValidateNull(rP("VALOR_VV")), ocMONEY)
txtValorVP.Text = Format$(ValidateNull(rP("VALOR_VP")), ocMONEY)
txtValorAV.Text = Format$(ValidateNull(rP("VALOR_AV")), ocMONEY)
txtValorAP.Text = Format$(ValidateNull(rP("VALOR_AP")), ocMONEY)
If IsNull(rP("VALOR_CX")) Then txtValorCX.Text = Format$(0, ocMONEY) Else txtValorCX.Text = Format$(rP("VALOR_CX"), ocMONEY)

If rP.State <> 0 Then rP.Close
Set rP = Nothing

txtMargemVV.Enabled = False
txtMargemVP.Enabled = False
txtMargemAV.Enabled = False
txtMargemAP.Enabled = False
txtValorVV.Enabled = False
txtValorVP.Enabled = False
txtValorAV.Enabled = False
txtValorAP.Enabled = False
txtValorCX.Enabled = False
cmdRepetir.Enabled = False
cmdRepetirLucro.Enabled = False

PrepararSomenteCusto = True
End Function

'Grava o CUSTO no ultimo registro do produto e refaz as margens; os precos de venda nao mudam
Private Sub SalvarSomenteCusto()
Dim cCusto As Currency
Dim sCusto As String

If Trim(txtCusto.Text) = "" Or Not IsNumeric(txtCusto.Text) Then
   MsgBox "Informe o custo.", vbExclamation
   txtCusto.SetFocus
   Exit Sub
End If

cCusto = CCur(txtCusto.Text)
If cCusto < 0 Then
   MsgBox "O custo não pode ser negativo.", vbExclamation
   txtCusto.SetFocus
   Exit Sub
End If

sCusto = Replace(CStr(cCusto), ",", ".")

'precos de venda ficam como estao e as margens sao refeitas sobre o custo novo: margem = (preco / custo - 1) * 100 (custo zero mantem a margem)
sSQL = "UPDATE Produtos_Precos SET CUSTO = " & sCusto
sSQL = sSQL & ", MARGEM_VV = CASE WHEN " & sCusto & " > 0 THEN CONVERT(DECIMAL(18,2), (ISNULL(VALOR_VV, 0) / " & sCusto & " - 1) * 100) ELSE MARGEM_VV END"
sSQL = sSQL & ", MARGEM_VP = CASE WHEN " & sCusto & " > 0 THEN CONVERT(DECIMAL(18,2), (ISNULL(VALOR_VP, 0) / " & sCusto & " - 1) * 100) ELSE MARGEM_VP END"
sSQL = sSQL & ", MARGEM_AV = CASE WHEN " & sCusto & " > 0 THEN CONVERT(DECIMAL(18,2), (ISNULL(VALOR_AV, 0) / " & sCusto & " - 1) * 100) ELSE MARGEM_AV END"
sSQL = sSQL & ", MARGEM_AP = CASE WHEN " & sCusto & " > 0 THEN CONVERT(DECIMAL(18,2), (ISNULL(VALOR_AP, 0) / " & sCusto & " - 1) * 100) ELSE MARGEM_AP END"
sSQL = sSQL & " WHERE (CODIGO = " & mlCodPreco & ")"
If SQLExecutaTratandoErro(sSQL) Then Exit Sub

Salvou = True
Me.Hide
End Sub

Private Sub cmdRepetir_Click()
txtMargemVP.Text = txtMargemVV.Text
txtMargemAV = txtMargemVV.Text
txtMargemAP = txtMargemVV.Text
CalcularPrecos
End Sub


Private Sub cmdRepetirLucro_Click()
txtCusto.Text = txtCustoAnt.Text
End Sub

Private Sub cmdSair_Click()
Produtos_AjustoPreco.Hide
End Sub

Private Sub cmdSalvar_Click()
Dim AutoNumeracao As Long

If mbSomenteCusto Then
   SalvarSomenteCusto
   Exit Sub
End If

If txtMargemVV.Text = "" Then Exit Sub
If txtMargemVP.Text = "" Then Exit Sub
If txtMargemAV.Text = "" Then Exit Sub
If txtMargemAP.Text = "" Then Exit Sub
If txtCusto.Text = "" Then Exit Sub

'valor da caixa em branco: mantem o da ultima linha de precos (txtValorCXAnt)
If Trim$(txtValorCX.Text) = "" And Trim$(txtValorCXAnt.Text) <> "" Then txtValorCX.Text = txtValorCXAnt.Text

'produto com EAN da caixa: o valor da caixa e obrigatorio
Dim sEANCx As String
sEANCx = Trim$(CStr(SQLExecutaRetorno("SELECT ISNULL(EANCaixa, '') AS r FROM produtos WHERE (codigo = " & Val(txtCodProduto.Text) & ")", "r", "")))
If sEANCx <> "" And UCase$(sEANCx) <> "SEM GTIN" Then
   If Val(Replace(Replace(txtValorCX.Text, ".", ""), ",", ".")) <= 0 Then
      MsgBox "Este produto tem EAN da caixa: informe o valor da caixa.", vbExclamation
      txtValorCX.SetFocus
      Exit Sub
   End If
End If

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
   AutoNumeracao & ", " & txtCodProduto.Text & ", CONVERT(DATETIME, '" & Format(Date, ocDATA) & "', 103), " & txtCodProduto.Text & ", 'AJUSTE', " & Replace(CDbl(varMargemVV), ",", ".") & ", " & Replace(CCur(txtValorVV.Text), ",", ".") & ", " & Replace(CDbl(varMargemVP), ",", ".") & ", " & Replace(CCur(txtValorVP.Text), ",", ".") & ", " & Replace(CDbl(varMargemAV), ",", ".") & ", " & Replace(CCur(txtValorAV.Text), ",", ".") & ", " & Replace(CDbl(varMargemAP), ",", ".") & ", " & Replace(CCur(txtValorAP.Text), ",", ".") & ", " & Replace(CCur(txtCusto.Text), ",", ".") & ", " & Replace(CCur(IIf(Trim$(txtValorCX.Text) = "", "0", txtValorCX.Text)), ",", ".") & "  );"
dbData.Execute sSQL
Debug.Print sSQL

LimparObjetos_Produtos
'cmdSalvar.Enabled = False
txtCodProduto.Text = ""
cmdSair_Click
End Sub

Private Sub CalcularPrecos()
Dim varValorCusto As Currency
If mbSomenteCusto Then Exit Sub     'no modo Inventario os precos de venda nao mudam
If txtCusto.Text = "" Then Exit Sub
varValorCusto = txtCusto.Text

'CALCULAR PREÇO - VAREJO A VISTA
Dim varMargemVV As Currency
Dim varValorVV As Currency

If txtMargemVV.Text = "" Then Exit Sub

varMargemVV = Left$(txtMargemVV.Text, Len(txtMargemVV.Text) - 1)

varValorVV = (varValorCusto * varMargemVV) / 100
varValorVV = varValorCusto + varValorVV
txtValorVV.Text = Format(varValorVV, ocMONEY)

'CALCULAR PREÇO - VAREJO A PRAZO
Dim varMargemVP As Currency
Dim varValorVP As Currency

If txtMargemVP.Text = "" Then Exit Sub

varMargemVP = Left$(txtMargemVP.Text, Len(txtMargemVP.Text) - 1)

varValorVP = (varValorCusto * varMargemVP) / 100
varValorVP = varValorCusto + varValorVP
txtValorVP.Text = Format(varValorVP, ocMONEY)

'CALCULAR PREÇO - ATACADO A VISTA
Dim varMargemAV As Currency
Dim varValorAV As Currency

If txtMargemAV.Text = "" Then Exit Sub

varMargemAV = Left$(txtMargemAV.Text, Len(txtMargemAV.Text) - 1)

varValorAV = (varValorCusto * varMargemAV) / 100
varValorAV = varValorCusto + varValorAV
txtValorAV.Text = Format(varValorAV, ocMONEY)

'CALCULAR PREÇO - ATACADO A PRAZO
Dim varMargemAP As Currency
Dim varValorAP As Currency

If txtMargemAP.Text = "" Then Exit Sub

varMargemAP = Left$(txtMargemAP.Text, Len(txtMargemAP.Text) - 1)

varValorAP = (varValorCusto * varMargemAP) / 100
varValorAP = varValorCusto + varValorAP
txtValorAP.Text = Format(varValorAP, ocMONEY)
End Sub

Private Sub Form_Activate()
txtCusto.SetFocus
End Sub


Private Sub Form_Load()
cmdSalvar.Enabled = True
End Sub


Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'so esconde se ainda esta na tela: o Unload feito pelo chamador depois do Hide dava erro 402 (ha outro modal por cima)
If Me.Visible Then Produtos_AjustoPreco.Hide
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
Private Sub txtCodProduto_Change()
Dim sSQL As String
Dim r As ADODB.Recordset
If txtCodProduto.Text = "" Then Exit Sub

sSQL = "SELECT * FROM produtos WHERE (codigo = " & txtCodProduto.Text & ");"
Set r = dbData.OpenRecordset(sSQL)

LimparObjetos_Produtos
MostrarDados_Produto r
MostrarObjetosPrecos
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
If a = 0 Then Exit Sub
b = txtValorAP.Text
c = ((b - a) / a) * 100

txtMargemAP.Text = FormatNumber(c, 2) & "%"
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
If a = 0 Then Exit Sub
b = txtValorAV.Text
c = ((b - a) / a) * 100

txtMargemAV.Text = FormatNumber(c, 2) & "%"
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
If a = 0 Then Exit Sub
b = txtValorVP.Text
c = ((b - a) / a) * 100

txtMargemVP.Text = FormatNumber(c, 2) & "%"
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
If a = 0 Then Exit Sub
b = txtValorVV.Text
c = ((b - a) / a) * 100

txtMargemVV.Text = FormatNumber(c, 2) & "%"
End Sub


