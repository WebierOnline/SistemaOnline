VERSION 5.00
Object = "{61159A24-3E03-4E76-9CA9-2396C6822B8F}#1.0#0"; "chamaleonbtn.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form frmVinculoProdutoXML 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Vincular Produtos da XML ao Cadastro"
   ClientHeight    =   9240
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10095
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9240
   ScaleWidth      =   10095
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSFlexGridLib.MSFlexGrid lstItens 
      Height          =   1815
      Left            =   60
      TabIndex        =   16
      Top             =   660
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   3201
      _Version        =   393216
      Rows            =   1
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      SelectionMode   =   1
      Appearance      =   0
   End
   Begin VB.Frame fraFornecedor 
      Caption         =   "PRODUTO SELECIONADO DA NOTA FISCAL DE ENTRADA"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   60
      TabIndex        =   1
      Top             =   2820
      Width           =   9960
      Begin VB.Label lblCProdVal 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   900
         TabIndex        =   2
         Top             =   240
         Width           =   1800
      End
      Begin VB.Label lblEANVal 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   900
         TabIndex        =   3
         Top             =   540
         Width           =   1800
      End
      Begin VB.Label lblXProdVal 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3840
         TabIndex        =   4
         Top             =   240
         Width           =   5940
      End
      Begin VB.Label lblUComVal 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3720
         TabIndex        =   5
         Top             =   540
         Width           =   1680
      End
      Begin VB.Label lblVUnComVal 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7440
         TabIndex        =   6
         Top             =   540
         Width           =   2280
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cód.Prod:"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   705
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "EAN:"
         Height          =   225
         Left            =   120
         TabIndex        =   21
         Top             =   540
         Width           =   585
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descricao:"
         Height          =   225
         Left            =   2880
         TabIndex        =   22
         Top             =   240
         Width           =   945
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Unidade:"
         Height          =   225
         Left            =   2880
         TabIndex        =   23
         Top             =   540
         Width           =   795
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Unit. Fornecedor:"
         Height          =   195
         Left            =   5640
         TabIndex        =   24
         Top             =   540
         Width           =   1635
      End
   End
   Begin VB.Frame fraVinculo 
      Caption         =   "Localizar produto interno"
      Height          =   4560
      Left            =   60
      TabIndex        =   7
      Top             =   3960
      Width           =   9960
      Begin VB.TextBox txtBusca 
         Height          =   315
         Left            =   120
         TabIndex        =   8
         Top             =   480
         Width           =   7140
      End
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "&Buscar"
         Height          =   315
         Left            =   7320
         TabIndex        =   9
         Top             =   480
         Width           =   1215
      End
      Begin MSFlexGridLib.MSFlexGrid lstProdutos 
         Height          =   3330
         Left            =   120
         TabIndex        =   10
         Top             =   840
         Width           =   9720
         _ExtentX        =   17145
         _ExtentY        =   5874
         _Version        =   393216
         Rows            =   1
         Cols            =   1
         FixedRows       =   0
         FixedCols       =   0
         SelectionMode   =   1
         Appearance      =   0
      End
      Begin VB.TextBox txtFracionamento 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1320
         TabIndex        =   11
         Text            =   "1"
         Top             =   4200
         Width           =   735
      End
      Begin ChamaleonBtn.chameleonButton cmdCopiarEAN2 
         Height          =   255
         Left            =   6000
         TabIndex        =   37
         Top             =   4200
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   450
         BTYPE           =   3
         TX              =   "Copiar EAN"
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
         MICON           =   "frmVinculoProdutoXML.frx":0000
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin ChamaleonBtn.chameleonButton cmdBuscarVinculo2 
         Height          =   255
         Left            =   7200
         TabIndex        =   38
         Top             =   4200
         Width           =   2595
         _ExtentX        =   4577
         _ExtentY        =   450
         BTYPE           =   3
         TX              =   "Buscar Vinculo Deste Produtos"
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
         MICON           =   "frmVinculoProdutoXML.frx":001C
         UMCOL           =   -1  'True
         SOFT            =   0   'False
         PICPOS          =   0
         NGREY           =   0   'False
         FX              =   0
         HAND            =   0   'False
         CHECK           =   0   'False
         VALUE           =   0   'False
      End
      Begin VB.Label lblBuscaHint 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Digite o ""Nome do Produto"" ou ""Código de Barra"" e clique Buscar:"
         ForeColor       =   &H00808080&
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   240
         Width           =   4725
      End
      Begin VB.Label lblListaHint 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*Selecione o produto interno correspondente:"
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
         Left            =   2160
         TabIndex        =   26
         Top             =   4320
         Width           =   3165
      End
      Begin VB.Label lblFracLabel 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Fracionamento:"
         Height          =   225
         Left            =   120
         TabIndex        =   27
         Top             =   4200
         Width           =   1320
      End
      Begin VB.Label lblFracHint 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "*unidades internas por embalagem do fornecedor"
         ForeColor       =   &H00808080&
         Height          =   195
         Left            =   2100
         TabIndex        =   17
         Top             =   4200
         Width           =   3465
      End
   End
   Begin VB.CommandButton cmdVincular 
      Caption         =   "&Vincular"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   120
      TabIndex        =   12
      Top             =   8580
      Width           =   2415
   End
   Begin VB.CommandButton cmdCadastrar 
      Caption         =   "C&adastrar da XML"
      Height          =   555
      Left            =   2640
      TabIndex        =   13
      Top             =   8580
      Width           =   2535
   End
   Begin VB.CommandButton cmdDesvincular 
      Caption         =   "&Desvincular"
      Height          =   555
      Left            =   5280
      TabIndex        =   19
      Top             =   8580
      Width           =   1440
   End
   Begin VB.CommandButton cmdAlterar 
      Caption         =   "&Alterar"
      Enabled         =   0   'False
      Height          =   555
      Left            =   6840
      TabIndex        =   34
      Top             =   8580
      Width           =   1440
   End
   Begin VB.CommandButton cmdEncerrar 
      Caption         =   "&Encerrar"
      Height          =   555
      Left            =   8340
      TabIndex        =   14
      Top             =   8580
      Width           =   1635
   End
   Begin ChamaleonBtn.chameleonButton cmdCopiarEAN1 
      Height          =   255
      Left            =   6240
      TabIndex        =   35
      Top             =   2520
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   450
      BTYPE           =   3
      TX              =   "Copiar EAN"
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
      MICON           =   "frmVinculoProdutoXML.frx":0038
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin ChamaleonBtn.chameleonButton cmdBuscarVinculo 
      Height          =   255
      Left            =   7440
      TabIndex        =   36
      Top             =   2520
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   450
      BTYPE           =   3
      TX              =   "Buscar Vinculo Deste Produtos"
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
      MICON           =   "frmVinculoProdutoXML.frx":0054
      UMCOL           =   -1  'True
      SOFT            =   0   'False
      PICPOS          =   0
      NGREY           =   0   'False
      FX              =   0
      HAND            =   0   'False
      CHECK           =   0   'False
      VALUE           =   0   'False
   End
   Begin VB.Label Label73 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      Caption         =   "    "
      Height          =   195
      Index           =   0
      Left            =   7500
      TabIndex        =   33
      Top             =   480
      Width           =   180
   End
   Begin VB.Label Label73 
      AutoSize        =   -1  'True
      BackColor       =   &H8000000D&
      Caption         =   "    "
      Height          =   195
      Index           =   2
      Left            =   8820
      TabIndex        =   32
      Top             =   480
      Width           =   180
   End
   Begin VB.Label Label74 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Legenda:"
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
      Left            =   6660
      TabIndex        =   31
      Top             =   480
      Width           =   810
   End
   Begin VB.Label Label74 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Com vinculo"
      Height          =   195
      Index           =   1
      Left            =   7800
      TabIndex        =   30
      Top             =   480
      Width           =   870
   End
   Begin VB.Label Label74 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sem vinculo"
      Height          =   195
      Index           =   3
      Left            =   9120
      TabIndex        =   29
      Top             =   480
      Width           =   870
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PRODUTOS DO SEU ESTOQUE ATUAL:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   60
      TabIndex        =   28
      Top             =   3720
      Width           =   3195
   End
   Begin VB.Label lblTituloLista 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "PRODUTOS DA NOTA FISCAL DE ENTRADA (XML):"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   60
      TabIndex        =   15
      Top             =   420
      Width           =   4140
   End
   Begin VB.Label lblContador 
      Alignment       =   2  'Center
      BackColor       =   &H00003399&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   9960
   End
   Begin VB.Label lblCustoCalc 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   255
      Left            =   180
      TabIndex        =   18
      Top             =   7020
      Width           =   9960
   End
End
Attribute VB_Name = "frmVinculoProdutoXML"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'==============================================================
' frmVinculoProdutoXML
' Formulario de vinculacao de produtos da NF-e ao cadastro interno.
'==============================================================
Option Explicit

'--- Propriedades publicas ---
Public NumeroEntrada As Long
Public MostrarTodos  As Boolean   'True = mostra todos (vinculados + pendentes)
Public cProdParaSelecionar As String

'--- Tipo para armazenar dados dos itens pendentes ---
Private Type tItemXML
   cProd      As String
   sEAN       As String
   Nome       As String
   uCom       As String
   vUnCom     As Double
   vUnTrib    As Double
   qCom       As Double
   NCM        As String
   CEST       As String
   Vinculado       As Boolean
   IDProdVinculado As Long
   '--- Tributacao ICMS ---
   ICMSCST    As String
   ICMSAliq   As Double
   pRedBC     As Double
   modBC      As Integer
   '--- Substituicao Tributaria ---
   pMVAST     As Double
   pICMSST    As Double
   pRedBCST   As Double
   modBCST    As Integer
   '--- IPI / PIS / COFINS ---
   IPICST     As String
   IPIAliq    As Double
   PISCST     As String
   PISAliq    As Double
   COFINSCST  As String
   COFINSAliq As Double
   CFOP       As String
   '--- Reforma Tributaria (IBS/CBS/IS) ---
   IBSCBSCST  As String
   IBSUFpAliq As Double
   IBSMunpAliq As Double
   CBSpAliq   As Double
   ISCST      As String
   ISpIS      As Double
End Type

Private arrItens()   As tItemXML
Private iTotalItens  As Integer
Private iSelecionado As Integer   '-1 = nenhum item selecionado

'--- Recordsets ---
Private TbBusca As ADODB.Recordset

'--- Array paralelo ao lstProdutos ---
Private arrIDProduto() As Long

'-1 = nenhum produto selecionado em lstProdutos ainda (so vira >= 0 apos um clique
'explicito do usuario, em lstProdutos_Click). Os botoes cmdVincular/cmdDesvincular/
'cmdAlterar so habilitam depois disso - nao basta o grid ter resultados carregados.
Private iProdSelecionado As Integer

'==============================================================
Private Sub Form_Load()
   On Error GoTo ErrForm_Load

   iSelecionado = -1
   iProdSelecionado = -1

   'Botoes inicialmente desabilitados ate o usuario selecionar itens
   cmdVincular.Enabled = False
   cmdDesvincular.Enabled = False
   cmdCadastrar.Enabled = False
   cmdAlterar.Enabled = False

   'Monta filtro: MostrarTodos carrega todos; caso contrario so pendentes
   Dim sWhere As String
   If MostrarTodos Then
      sWhere = "WHERE CodigoNota = " & NumeroEntrada
   Else
      sWhere = "WHERE CodigoNota = " & NumeroEntrada & _
               "  AND (CodigoProduto = 0 OR CodigoProduto IS NULL)"
   End If

   Dim rs As New ADODB.Recordset
   RsOpen rs, "SELECT Item, Referencia AS cProd, ISNULL(EAN,'') AS EAN, " & _
              "       NomeProduto, UnidadeComercial AS uCom, " & _
              "       ValorUnitarioComercializacao AS vUnCom, " & _
              "       ISNULL(QuantidadeComercial,0) AS qCom, " & _
              "       ISNULL(ValorUnitarioTributario,0) AS vUnTrib, " & _
              "       ISNULL(NCM,'') AS NCM, ISNULL(CEST,'') AS CEST, " & _
              "       ISNULL(CST,'') AS ICMSCST, ISNULL(pICMS,0) AS ICMSAliq, " & _
              "       ISNULL(pRedBC,0) AS pRedBC, ISNULL(modBC,3) AS modBC, " & _
              "       ISNULL(pMVAST,0) AS pMVAST, ISNULL(pICMSST,0) AS pICMSST, " & _
              "       ISNULL(pRedBCST,0) AS pRedBCST, ISNULL(modBCST,4) AS modBCST, " & _
              "       ISNULL(IPICST,'') AS IPICST, ISNULL(IPIpIPI,0) AS IPIAliq, " & _
              "       ISNULL(pisCST,'') AS PISCST, ISNULL(PISpPIS,0) AS PISAliq, " & _
              "       ISNULL(cofinsCST,'') AS COFINSCST, " & _
              "       ISNULL(COFINSpCOFINS,0) AS COFINSAliq, " & _
              "       ISNULL(CFOP,'') AS CFOP, " & _
              "       ISNULL(IBSCBSCST,'') AS IBSCBSCST, " & _
              "       ISNULL(IBSUFpAliq,0) AS IBSUFpAliq, ISNULL(IBSMunpAliq,0) AS IBSMunpAliq, " & _
              "       ISNULL(CBSpAliq,0) AS CBSpAliq, " & _
              "       ISNULL(ISCST,'') AS ISCST, ISNULL(ISpIS,0) AS ISpIS, " & _
              "       ISNULL(CodigoProduto, 0) AS IDProdVinculado, " & _
              "       CASE WHEN (CodigoProduto IS NULL OR CodigoProduto = 0) " & _
              "            THEN 0 ELSE 1 END AS jaVinculado " & _
              "FROM EntradaEstoqueItens " & sWhere & " ORDER BY Item"

   If rs.EOF Then
      If MostrarTodos Then
         MsgBox "Nenhum item encontrado para esta entrada.", vbInformation
      Else
         MsgBox "Todos os produtos desta entrada ja foram identificados.", vbInformation
      End If
      rs.Close
      Unload Me
      Exit Sub
   End If

   'Conta manualmente
   Dim n As Integer
   n = 0
   Do While Not rs.EOF
      n = n + 1
      rs.MoveNext
   Loop
   iTotalItens = n
   rs.MoveFirst

   ReDim arrItens(0 To iTotalItens - 1)

   'Popula array
   n = 0
   Do While Not rs.EOF
      With arrItens(n)
         .cProd = rs!cProd & ""
         .sEAN = rs!EAN & ""
         .Nome = rs!NomeProduto & ""
         .uCom = rs!uCom & ""
         .NCM = rs!NCM & ""
         .CEST = rs!CEST & ""
         .ICMSCST = rs!ICMSCST & ""
         .IPICST = rs!IPICST & ""
         .PISCST = rs!PISCST & ""
         .COFINSCST = rs!COFINSCST & ""
         .CFOP = rs!CFOP & ""
         .vUnCom = 0
         .vUnTrib = 0
         .qCom = 0
         .ICMSAliq = 0: .pRedBC = 0: .modBC = 3
         .pMVAST = 0: .pICMSST = 0: .pRedBCST = 0: .modBCST = 4
         .IPIAliq = 0: .PISAliq = 0: .COFINSAliq = 0
         .IBSUFpAliq = 0: .IBSMunpAliq = 0: .CBSpAliq = 0: .ISpIS = 0
         .IBSCBSCST = rs!IBSCBSCST & "": .ISCST = rs!ISCST & ""
         .Vinculado = (rs!jaVinculado <> 0)
         .IDProdVinculado = 0
         On Error Resume Next
         .IDProdVinculado = CLng(rs!IDProdVinculado)
         On Error GoTo ErrForm_Load
         On Error Resume Next
         .vUnCom = CDbl(rs!vUnCom)
         .vUnTrib = CDbl(rs!vUnTrib)
         .qCom = CDbl(rs!qCom)
         .ICMSAliq = CDbl(rs!ICMSAliq)
         .pRedBC = CDbl(rs!pRedBC): .modBC = CInt(rs!modBC)
         .pMVAST = CDbl(rs!pMVAST): .pICMSST = CDbl(rs!pICMSST)
         .pRedBCST = CDbl(rs!pRedBCST): .modBCST = CInt(rs!modBCST)
         .IPIAliq = CDbl(rs!IPIAliq)
         .PISAliq = CDbl(rs!PISAliq): .COFINSAliq = CDbl(rs!COFINSAliq)
         .IBSUFpAliq = CDbl(rs!IBSUFpAliq): .IBSMunpAliq = CDbl(rs!IBSMunpAliq)
         .CBSpAliq = CDbl(rs!CBSpAliq): .ISpIS = CDbl(rs!ISpIS)
         On Error GoTo ErrForm_Load
      End With
      n = n + 1
      rs.MoveNext
   Loop
   rs.Close

   'Inicializa FlexGrid
   lstItens.rows = iTotalItens
   lstItens.Cols = 5
   lstItens.ColWidth(0) = 1100
   lstItens.ColWidth(1) = 5200
   lstItens.ColWidth(2) = 700
   lstItens.ColWidth(3) = 1500
   lstItens.ColWidth(4) = 600
   lstItens.ColAlignment(0) = 6
   lstItens.ColAlignment(1) = 1
   lstItens.ColAlignment(2) = 1
   lstItens.ColAlignment(3) = 1
   lstItens.ColAlignment(4) = 1
   For n = 0 To iTotalItens - 1
      Dim jcI As Integer, cForeI As Long
      cForeI = IIf(arrItens(n).Vinculado, vbBlack, RGB(0, 0, 128))
      For jcI = 0 To 4
         lstItens.Row = n: lstItens.Col = jcI
         lstItens.CellBackColor = lstItens.BackColor
         lstItens.CellForeColor = cForeI
      Next jcI
      lstItens.Row = n
      lstItens.Col = 0: lstItens.Text = arrItens(n).cProd
      lstItens.Col = 1: lstItens.Text = arrItens(n).Nome
      lstItens.Col = 2: lstItens.Text = arrItens(n).uCom
      lstItens.Col = 3: lstItens.Text = arrItens(n).sEAN
      lstItens.Col = 4: lstItens.Text = IIf(arrItens(n).Vinculado, "[OK]", "")
   Next n

   'Inicializa colunas do lstProdutos
   lstProdutos.Cols = 4
   lstProdutos.ColWidth(0) = 1100
   lstProdutos.ColWidth(1) = 5200
   lstProdutos.ColWidth(2) = 700
   lstProdutos.ColWidth(3) = 1500
   lstProdutos.ColAlignment(0) = 6
   lstProdutos.ColAlignment(1) = 1
   lstProdutos.ColAlignment(2) = 1
   lstProdutos.ColAlignment(3) = 1

   Set TbBusca = New ADODB.Recordset
   ReDim arrIDProduto(0)

   'Seleciona o primeiro item pendente automaticamente
   Dim iPrimeiro As Integer
   iPrimeiro = -1
   For n = 0 To iTotalItens - 1
      If Not arrItens(n).Vinculado Then iPrimeiro = n: Exit For
   Next n
   If iPrimeiro < 0 Then iPrimeiro = 0   'se todos vinculados, vai para o primeiro
   'Se foi pedido para pre-selecionar um produto especifico
   If Trim(cProdParaSelecionar) <> "" Then
      Dim nBusca As Integer
      For nBusca = 0 To iTotalItens - 1
         If arrItens(nBusca).cProd = Trim(cProdParaSelecionar) Then
            iPrimeiro = nBusca
            Exit For
         End If
      Next nBusca
   End If
   lstItens.Row = iPrimeiro
   lstItens_Click

   Exit Sub

ErrForm_Load:
   MsgBox "Erro ao abrir formulario de vinculacao:" & vbCrLf & _
          "Numero: " & Err.Number & vbCrLf & _
          "Descricao: " & Err.Description, vbCritical, "Erro"
   Unload Me
End Sub


'Atualiza texto e cor de uma linha do FlexGrid
Private Sub AtualizarItemLista(idx As Integer)
   Dim jcA As Integer, cBackA As Long, cForeA As Long
   If idx = iSelecionado Then
      cBackA = RGB(0, 102, 204): cForeA = vbWhite
   ElseIf arrItens(idx).Vinculado Then
      cBackA = lstItens.BackColor: cForeA = vbBlack
   Else
      cBackA = lstItens.BackColor: cForeA = RGB(0, 0, 128)
   End If
   For jcA = 0 To 4
      lstItens.Row = idx: lstItens.Col = jcA
      lstItens.CellBackColor = cBackA
      lstItens.CellForeColor = cForeA
   Next jcA
   lstItens.Row = idx
   lstItens.Col = 0: lstItens.Text = arrItens(idx).cProd
   lstItens.Col = 1: lstItens.Text = arrItens(idx).Nome
   lstItens.Col = 2: lstItens.Text = arrItens(idx).uCom
   lstItens.Col = 3: lstItens.Text = arrItens(idx).sEAN
   lstItens.Col = 4: lstItens.Text = IIf(arrItens(idx).Vinculado, "[OK]", "")
End Sub

'A tela VinculoXMLProduto_Consulta pode alterar o vinculo (CodigoProduto) desta nota
'por fora, direto no banco (via lNotaOrigem). Como arrItens() so e lido do banco uma
'vez, no Form_Load, precisamos reconsultar e atualizar a tela ao voltar de la - senao
'o [OK] fica desatualizado (so corrigia fechando e reabrindo o formulario).
Private Sub RecarregarStatusItens()
   Dim rStatus As ADODB.Recordset
   RsOpen rStatus, "SELECT Referencia AS cProd, ISNULL(CodigoProduto,0) AS IDProdVinculado " & _
                  "FROM EntradaEstoqueItens WHERE CodigoNota = " & NumeroEntrada

   Dim nR As Integer
   For nR = 0 To iTotalItens - 1
      rStatus.MoveFirst
      Do While Not rStatus.EOF
         If Trim(rStatus!cProd & "") = arrItens(nR).cProd Then
            Dim lIDAtual As Long
            lIDAtual = 0
            On Error Resume Next
            lIDAtual = CLng(rStatus!IDProdVinculado)
            On Error GoTo 0
            arrItens(nR).IDProdVinculado = lIDAtual
            arrItens(nR).Vinculado = (lIDAtual <> 0)
            Exit Do
         End If
         rStatus.MoveNext
      Loop
      AtualizarItemLista nR
   Next nR
   If rStatus.State <> 0 Then rStatus.Close

   'AtualizarItemLista move lstItens.Row pra cada linha que redesenha (efeito colateral);
   'sem isso, Row fica parado na ULTIMA linha do loop, e o proximo clique em
   'cmdBuscarVinculo (que le lstItens.Row direto) acabaria pegando o item errado
   If iSelecionado >= 0 Then lstItens.Row = iSelecionado

   'Reatualiza tambem o realce (vermelho) do produto vinculado no lstProdutos,
   'que tambem e desenhado a partir do arrItens() em memoria
   If iSelecionado >= 0 Then cmdBuscar_Click
   AtualizarBotoes
End Sub

'==============================================================
Private Sub lstItens_Click()
   Dim idx As Integer
   Dim iPrev As Integer
   iPrev = iSelecionado   'salva selecao anterior antes de atualizar

   idx = lstItens.Row
   If idx < 0 Or idx >= iTotalItens Then Exit Sub

   'Restaura cor da linha anteriormente selecionada
   If iPrev >= 0 And iPrev <> idx Then
      Dim jcP As Integer, cForeP As Long
      cForeP = IIf(arrItens(iPrev).Vinculado, vbBlack, RGB(0, 0, 128))
      For jcP = 0 To 4
         lstItens.Row = iPrev: lstItens.Col = jcP
         lstItens.CellBackColor = lstItens.BackColor
         lstItens.CellForeColor = cForeP
      Next jcP
      lstItens.Row = idx
   End If

   iSelecionado = idx

   'Pinta linha selecionada em azul (todas as colunas)
   Dim jcS As Integer
   For jcS = 0 To 4
      lstItens.Col = jcS
      lstItens.CellBackColor = RGB(0, 102, 204)
      lstItens.CellForeColor = vbWhite
   Next jcS

   'Preenche painel do fornecedor
   lblContador.Caption = "Item " & (idx + 1) & " de " & iTotalItens & _
                         " - Entrada N" & Chr(186) & " " & NumeroEntrada & _
                         IIf(arrItens(idx).Vinculado, "  [JA VINCULADO - clique Vincular para alterar]", "")

   lblCProdVal.Caption = arrItens(idx).cProd
   lblEANVal.Caption = arrItens(idx).sEAN
   lblXProdVal.Caption = arrItens(idx).Nome
   lblUComVal.Caption = arrItens(idx).uCom
   lblVUnComVal.Caption = FormatNumber(arrItens(idx).vUnCom, 2)

   'Limpa busca
   LimparProdutos
   ReDim arrIDProduto(0)
   lblCustoCalc.Caption = ""
   txtFracionamento.Text = "1"

   'Coloca palavras acumuladas no txtBusca (minimo 5 chars) e busca automaticamente
   Dim sNome As String
   Dim sParts() As String
   Dim sTermo As String
   Dim j As Integer
   sNome = Trim(arrItens(idx).Nome)
   sParts = Split(sNome, " ")
   sTermo = ""
   For j = 0 To UBound(sParts)
      If Len(Trim(sParts(j))) > 0 Then
         If Len(sTermo) = 0 Then
            sTermo = Trim(sParts(j))
         Else
            sTermo = sTermo & " " & Trim(sParts(j))
         End If
         If Len(sTermo) >= 5 Then Exit For
      End If
   Next j
   txtBusca.Text = sTermo

   'Busca automaticamente ao selecionar item
   cmdBuscar_Click

   'Atualiza estado dos botoes conforme item selecionado
   AtualizarBotoes
End Sub

'==============================================================
Private Sub cmdBuscar_Click()
   If Vazio(txtBusca.Text) Then
      MsgBox "Digite um termo para buscar.", vbExclamation
      Exit Sub
   End If

   Dim sTermo As String
   sTermo = Replace(Trim(txtBusca.Text), "'", "''")

   If TbBusca.State = 1 Then TbBusca.Close
   RsOpen TbBusca, "SELECT Codigo, DESCRICAO, EAN, unid_medida " & _
                   "FROM Produtos " & _
                   "WHERE DESCRICAO LIKE '%" & sTermo & "%' " & _
                   "   OR EAN        LIKE '%" & sTermo & "%' " & _
                   "   OR COD_BARRA  LIKE '%" & sTermo & "%' " & _
                   "   OR CAST(Codigo AS VARCHAR) = '" & sTermo & "' " & _
                   "ORDER BY DESCRICAO"

   LimparProdutos
   ReDim arrIDProduto(0)

   If TbBusca.EOF Then
      lstProdutos.Row = 0: lstProdutos.Col = 1
      lstProdutos.Text = "  (nenhum produto encontrado)"
      AtualizarBotoes
      Exit Sub
   End If

   Dim n As Integer
   n = 0
   Do While Not TbBusca.EOF
      n = n + 1
      ReDim Preserve arrIDProduto(n)
      arrIDProduto(n) = TbBusca!Codigo

      Dim sEAN As String
      sEAN = TbBusca!EAN & ""
      If Vazio(sEAN) Then sEAN = "(sem EAN)"

      AdicionarProduto CStr(TbBusca!Codigo), _
                       TbBusca!descricao & "", _
                       TbBusca!unid_medida & "", _
                       sEAN
      TbBusca.MoveNext
   Loop

   'Se o item selecionado ja esta vinculado, pinta o produto vinculado em vermelho
   If iSelecionado >= 0 Then
      If arrItens(iSelecionado).Vinculado Then
         Dim idVinc As Long
         idVinc = arrItens(iSelecionado).IDProdVinculado
         If idVinc > 0 Then
            Dim k As Integer
            For k = 1 To UBound(arrIDProduto)
               If arrIDProduto(k) = idVinc Then
                  Dim jcK As Integer
                  For jcK = 0 To 3
                     lstProdutos.Row = k - 1: lstProdutos.Col = jcK
                     lstProdutos.CellForeColor = RGB(180, 0, 0)
                     lstProdutos.CellBackColor = lstProdutos.BackColor
                  Next jcK
                  Exit For
               End If
            Next k
         End If
      End If
   End If

   AtualizarBotoes
End Sub

'Abre a tela global de vinculos (VinculoXMLProduto_Consulta), pre-filtrada pelo item
'marcado em lstItens (produto que chegou na XML). Se o item tem EAN confiavel, filtra
'por esse EAN do lado Compra (mais preciso, cruza qualquer fornecedor). Sem EAN (ou
'"SEM GTIN"), cai pro filtro por Fornecedor (o desta nota) - nao depende de EAN nenhum.
Private Sub cmdBuscarVinculo_Click()
   'Le a linha direto do grid (nao confia em iSelecionado, que so atualiza dentro do
   'evento lstItens_Click e pode ficar um clique atrasado se esse evento nao disparar)
   Dim idxBV As Integer
   idxBV = lstItens.Row
   If idxBV < 0 Or idxBV >= iTotalItens Then
      MsgBox "Selecione um item na lista de cima (Produtos da Nota Fiscal de Entrada) antes de buscar o vinculo.", vbExclamation
      Exit Sub
   End If

   Dim item As tItemXML
   item = arrItens(idxBV)

   Dim IDFornBusca As Long
   IDFornBusca = SQLExecutaRetorno("SELECT CodigoCorrentista FROM EntradaEstoque WHERE CodigoNota = " & NumeroEntrada, "CodigoCorrentista", 0)

   Dim sFornNome As String
   sFornNome = SQLExecutaRetorno("SELECT razao FROM fornecedor WHERE codigo = " & IDFornBusca, "razao", "")

   Load VinculoXMLProduto_Consulta
   VinculoXMLProduto_Consulta.sEANInicial = ""
   VinculoXMLProduto_Consulta.sFornecedorInicial = ""
   VinculoXMLProduto_Consulta.bBuscarCompra = True
   VinculoXMLProduto_Consulta.lNotaOrigem = NumeroEntrada
   If Not Vazio(item.sEAN) And UCase(item.sEAN) <> "SEM GTIN" Then
      VinculoXMLProduto_Consulta.sEANInicial = item.sEAN
   Else
      VinculoXMLProduto_Consulta.sFornecedorInicial = sFornNome
   End If
   VinculoXMLProduto_Consulta.AplicarFiltroInicial
   VinculoXMLProduto_Consulta.Show vbModal, Me
   Unload VinculoXMLProduto_Consulta
   RecarregarStatusItens
End Sub

'Copia pra area de transferencia o EAN do item marcado em lstItens (produto da XML)
Private Sub cmdCopiarEAN1_Click()
   'Le a linha direto do grid - mesmo motivo do cmdBuscarVinculo_Click acima
   Dim idxCE1 As Integer
   idxCE1 = lstItens.Row
   If idxCE1 < 0 Or idxCE1 >= iTotalItens Then
      MsgBox "Selecione um item na lista de cima (Produtos da Nota Fiscal de Entrada).", vbExclamation
      Exit Sub
   End If

   Dim sEANCopiar1 As String
   sEANCopiar1 = Trim(arrItens(idxCE1).sEAN)
   If Vazio(sEANCopiar1) Or UCase(sEANCopiar1) = "SEM GTIN" Then
      MsgBox "Esse item nao tem EAN.", vbInformation
      Exit Sub
   End If

   Clipboard.Clear
   Clipboard.SetText sEANCopiar1
   MsgBox "EAN copiado: " & sEANCopiar1, vbInformation
End Sub

'Copia pra area de transferencia o EAN do produto marcado em lstProdutos (estoque interno)
Private Sub cmdCopiarEAN2_Click()
   Dim idxLista2 As Integer
   idxLista2 = lstProdutos.Row + 1
   Dim bProdValido2 As Boolean
   bProdValido2 = False
   If idxLista2 >= 1 Then
      If idxLista2 <= UBound(arrIDProduto) Then
         bProdValido2 = (arrIDProduto(idxLista2) <> 0)
      End If
   End If
   If Not bProdValido2 Then
      MsgBox "Selecione um produto na lista de baixo (Produtos do seu estoque atual).", vbExclamation
      Exit Sub
   End If

   Dim sEANCopiar2 As String
   sEANCopiar2 = Trim(lstProdutos.TextMatrix(lstProdutos.Row, 3))
   If Vazio(sEANCopiar2) Then
      MsgBox "Esse produto nao tem EAN cadastrado.", vbInformation
      Exit Sub
   End If

   Clipboard.Clear
   Clipboard.SetText sEANCopiar2
   MsgBox "EAN copiado: " & sEANCopiar2, vbInformation
End Sub

'Abre VinculoXMLProduto_Consulta filtrada pelo EAN do produto marcado em lstProdutos
'(estoque interno) - diferente do cmdBuscarVinculo (lstItens), aqui o EAN vem do
'cadastro interno, entao busca do lado Interno (nao Compra).
Private Sub cmdBuscarVinculo2_Click()
   Dim idxLista3 As Integer
   idxLista3 = lstProdutos.Row + 1
   Dim bProdValido3 As Boolean
   bProdValido3 = False
   If idxLista3 >= 1 Then
      If idxLista3 <= UBound(arrIDProduto) Then
         bProdValido3 = (arrIDProduto(idxLista3) <> 0)
      End If
   End If
   If Not bProdValido3 Then
      MsgBox "Selecione um produto na lista de baixo (Produtos do seu estoque atual).", vbExclamation
      Exit Sub
   End If

   Dim sEANBusca3 As String
   sEANBusca3 = Trim(lstProdutos.TextMatrix(lstProdutos.Row, 3))
   If Vazio(sEANBusca3) Then
      MsgBox "Esse produto nao tem EAN cadastrado.", vbInformation
      Exit Sub
   End If

   Load VinculoXMLProduto_Consulta
   VinculoXMLProduto_Consulta.sEANInicial = sEANBusca3
   VinculoXMLProduto_Consulta.sFornecedorInicial = ""
   VinculoXMLProduto_Consulta.bBuscarCompra = False
   VinculoXMLProduto_Consulta.lNotaOrigem = NumeroEntrada
   VinculoXMLProduto_Consulta.AplicarFiltroInicial
   VinculoXMLProduto_Consulta.Show vbModal, Me
   Unload VinculoXMLProduto_Consulta
   RecarregarStatusItens
End Sub

'==============================================================
Private Sub txtBusca_KeyPress(KeyAscii As Integer)
KeyAscii = Asc(UCase(Chr(KeyAscii)))
If KeyAscii = 13 Then cmdBuscar_Click
End Sub

'==============================================================
Private Sub txtFracionamento_Change()
   AtualizarCustoCalc
End Sub

Private Sub lstProdutos_Click()
   iProdSelecionado = lstProdutos.Row
   AtualizarCustoCalc
   AtualizarBotoes
End Sub

Private Sub AtualizarCustoCalc()
   Dim idxP As Integer
   idxP = lstProdutos.Row + 1
   If iSelecionado < 0 Or idxP > UBound(arrIDProduto) Then
      lblCustoCalc.Caption = ""
      Exit Sub
   End If
   If arrIDProduto(idxP) = 0 Then
      lblCustoCalc.Caption = ""
      Exit Sub
   End If
   Dim frac As Double
   frac = Val(txtFracionamento.Text)
   If frac <= 0 Then frac = 1
   Dim vUnCom As Double
   vUnCom = arrItens(iSelecionado).vUnCom
   Dim custo As Double
   custo = vUnCom / frac
   lblCustoCalc.Caption = "Custo unit" & Chr(225) & "rio calculado: R$ " & Format(custo, "##,##0.0000") & _
                          "   (R$ " & Format(vUnCom, "##,##0.0000") & " / " & CStr(frac) & " unidades)"
End Sub

'==============================================================
Private Sub cmdVincular_Click()
   If iSelecionado < 0 Then
      MsgBox "Selecione um item da lista.", vbExclamation
      Exit Sub
   End If
   Dim idxLista As Integer
   idxLista = lstProdutos.Row + 1
   Dim bProdValido2 As Boolean
   bProdValido2 = False
   If idxLista >= 1 Then
      If idxLista <= UBound(arrIDProduto) Then
         bProdValido2 = (arrIDProduto(idxLista) <> 0)
      End If
   End If
   If Not bProdValido2 Then
      MsgBox "Selecione o produto interno na lista.", vbExclamation
      Exit Sub
   End If

   Dim frac As Double
   frac = Val(txtFracionamento.Text)
   If frac <= 0 Then
      MsgBox "O fracionamento deve ser maior que zero.", vbExclamation
      Exit Sub
   End If

   Dim IDProdSel As Long
   IDProdSel = arrIDProduto(idxLista)

   If Not ExecutarVinculo(IDProdSel, frac) Then Exit Sub

   'Marca item como vinculado na lista
   arrItens(iSelecionado).Vinculado = True
   arrItens(iSelecionado).IDProdVinculado = IDProdSel
   AtualizarItemLista iSelecionado

   'Avanca para o proximo item pendente automaticamente
   AvancarParaProximo

   VerificarConclusao
End Sub

'==============================================================
Private Sub cmdCadastrar_Click()
   If iSelecionado < 0 Then
      MsgBox "Selecione um item da lista.", vbExclamation
      Exit Sub
   End If

   Dim frac As Double
   frac = Val(txtFracionamento.Text)
   If frac <= 0 Then frac = 1

   Dim item As tItemXML
   item = arrItens(iSelecionado)

   ' Exibir form de escolha do modo de cadastro
   Load frmModoVenda
   frmModoVenda.SetNome item.Nome
   frmModoVenda.Show vbModal, Me
   Dim nEscolha As Integer
   nEscolha = frmModoVenda.Escolha
   Unload frmModoVenda
   If nEscolha = 0 Then Exit Sub

   Dim bVarejo As Boolean
   bVarejo = (nEscolha = 2)

   'Unidade convertida para 2 chars maiusculo
   Dim sUnidade As String
   sUnidade = ConverterUnidade(item.uCom, bVarejo)

   'Tributacao conforme regime da revenda
   Dim iRegime As Integer
   iRegime = var_RegimeEmpresa
   If iRegime = 0 Then
      iRegime = SQLExecutaRetorno("SELECT ISNULL(CRT,1) r FROM empresa", "r", 1)
   End If

   'CFOP e CST/CSOSN de venda pela tabela de conversao (Fiscal > Conversao CFOP/CST, TbConversaoFiscal): regime da
   'empresa + CST/CSOSN e CFOP do XML. Antes era fixo: o CSOSN do fornecedor do Simples nao era tratado e, no regime
   'normal, o CST do fornecedor era copiado (ex.: CST 10 da compra ia para a venda no lugar de 60).
   Dim sCFOPSaida As String, sCSTTabela As String
   Dim rConv As ADODB.Recordset
   On Error Resume Next
   RsOpen rConv, "SELECT CAST(CFOPVenda AS VARCHAR(4)) AS CFOP, CSTVenda FROM dbo.ConversaoFiscalVenda(" & iRegime & ", '" & Replace(item.ICMSCST, "'", "") & "', " & Val(item.CFOP) & ")"
   If Not rConv Is Nothing Then
      If rConv.State <> 0 Then
         If Not rConv.EOF Then
            sCFOPSaida = rConv!CFOP & ""
            sCSTTabela = rConv!CSTVenda & ""
         End If
         rConv.Close
      End If
   End If
   Set rConv = Nothing
   Err.Clear
   On Error GoTo 0
   If sCFOPSaida = "" Then
      'tabela ausente (script 172 nao aplicado): padrao de revenda tributada
      sCFOPSaida = "5102"
      sCSTTabela = IIf(iRegime = 2 Or iRegime = 3, "000", "102")
   End If
   Dim sICMSCST    As String
   Dim dICMSAliq   As Double
   Dim dpRedBC     As Double
   Dim sIPICST     As String
   Dim dIPIAliq    As Double
   Dim sPISCST     As String
   Dim dPISAliq    As Double
   Dim sCOFINSCST  As String
   Dim dCOFINSAliq As Double

   If iRegime = 1 Or iRegime = 2 Then
      'Simples Nacional: ICMSCST depende do CFOP de saida
      sICMSCST = sCSTTabela   'CSOSN da tabela de conversao
      dICMSAliq = 0: dpRedBC = 0
      sIPICST = "99": dIPIAliq = 0
      sPISCST = "07": dPISAliq = 0
      sCOFINSCST = "07": dCOFINSAliq = 0
   Else
      'Regime Normal: usa valores da NF-e de entrada
      sICMSCST = sCSTTabela: dICMSAliq = item.ICMSAliq   'CST de venda da tabela (origem do XML)
      dpRedBC = item.pRedBC
      sIPICST = item.IPICST: dIPIAliq = item.IPIAliq
      sPISCST = item.PISCST: dPISAliq = item.PISAliq
      sCOFINSCST = item.COFINSCST: dCOFINSAliq = item.COFINSAliq
   End If

   Dim sDesc   As String
   Dim sEANCad As String

   If bVarejo Then
      'Varejo: exibe form para o usuario informar EAN da unidade
      Load frmCadProdXML
      frmCadProdXML.PubNome = item.Nome
      frmCadProdXML.PubUnidade = sUnidade
      frmCadProdXML.PubNCM = item.NCM
      frmCadProdXML.PubCEST = item.CEST
      frmCadProdXML.PubICMSCST = sICMSCST
      frmCadProdXML.PubPISCST = sPISCST
      frmCadProdXML.PubCOFINSCST = sCOFINSCST
      frmCadProdXML.PubValorUnit = item.vUnCom / frac
      frmCadProdXML.PubRegime = iRegime
      frmCadProdXML.InicializarUI
      frmCadProdXML.Show vbModal, Me
      If frmCadProdXML.Cancelado Then
         Unload frmCadProdXML
         Exit Sub
      End If
      sDesc = frmCadProdXML.ResDescricao
      sEANCad = frmCadProdXML.ResEAN
      sUnidade = frmCadProdXML.ResUnidade
      Unload frmCadProdXML
   Else
      'Atacado: usa nome e EAN da caixa conforme NF-e
      Dim sEANAtac As String
      sEANAtac = Trim(item.sEAN)
      If nEscolha <> 3 And sEANAtac <> "" And UCase(sEANAtac) <> "SEM GTIN" Then
         Dim sEANAtacEsc As String
         sEANAtacEsc = Replace(sEANAtac, "'", "''")
         Dim lQtdDupAtac As Long
         lQtdDupAtac = SQLExecutaRetorno("SELECT COUNT(*) r FROM Produtos WHERE LTRIM(RTRIM(ISNULL(COD_BARRA,''))) = '" & sEANAtacEsc & "' OR LTRIM(RTRIM(ISNULL(EAN,''))) = '" & sEANAtacEsc & "'", "r", 0)
         If lQtdDupAtac > 0 Then
            Dim lCodDupAtac As Long
            lCodDupAtac = SQLExecutaRetorno("SELECT TOP 1 Codigo r FROM Produtos WHERE LTRIM(RTRIM(ISNULL(COD_BARRA,''))) = '" & sEANAtacEsc & "' OR LTRIM(RTRIM(ISNULL(EAN,''))) = '" & sEANAtacEsc & "'", "r", 0)
            Dim sDescAtac As String
            sDescAtac = SQLExecutaRetorno("SELECT ISNULL(DESCRICAO,'') r FROM Produtos WHERE Codigo = " & lCodDupAtac, "r", "")
            MsgBox "Ja existe um produto cadastrado com este codigo de barras:" & vbCrLf & vbCrLf & _
                   "EAN: " & sEANAtac & vbCrLf & _
                   "Descricao: " & sDescAtac & vbCrLf & vbCrLf & _
                   "Verifique se o produto ja esta cadastrado antes de criar um novo.", _
                   vbExclamation, "Codigo de Barras Duplicado"
            Exit Sub
         End If
      End If
      If nEscolha = 3 Then
         If MsgBox("Deseja fazer o cadastro do produto abaixo?" & vbCrLf & vbCrLf & _
                   "Descricao: " & item.Nome & vbCrLf & _
                   "EAN      : " & item.sEAN & vbCrLf & _
                   "Unidade  : " & sUnidade, _
                   vbQuestion + vbYesNo, "Cadastrar Produto - Manual") = vbNo Then Exit Sub
      Else
         If MsgBox("Criar produto (ATACADO) com os dados da XML?" & vbCrLf & vbCrLf & _
                   "Descricao: " & item.Nome & vbCrLf & _
                   "Unidade  : " & sUnidade & vbCrLf & _
                   "NCM      : " & item.NCM, _
                   vbQuestion + vbYesNo, "Cadastrar Produto - Atacado") = vbNo Then Exit Sub
      End If
      sDesc = item.Nome
      sEANCad = item.sEAN
   End If

   ' MANUAL: abre Produtos_Cadastro pre-preenchido com dados da XML
   If nEscolha = 3 Then
      Dim lMaxCodAnt As Long
      lMaxCodAnt = SQLExecutaRetorno("SELECT ISNULL(MAX(CODIGO),0) r FROM Produtos", "r", 0)

      Load Produtos_Cadastro
      Produtos_Cadastro.SSTab1.Tab = 0
      Produtos_Cadastro.CriarNovoProduto

      ' Dados basicos
      If item.sEAN = "SEM GTIN" Or item.sEAN = "" Then
          Produtos_Cadastro.txtCodBarra.Text = ""
          Produtos_Cadastro.txtEAN.Text = ""
      Else
          Produtos_Cadastro.txtCodBarra.Text = item.sEAN
          Produtos_Cadastro.txtEAN.Text = item.sEAN
      End If
      Produtos_Cadastro.txtDescricao.Text = item.Nome
      Dim sUnidadeCad As String
      sUnidadeCad = ConverterUnidade(item.uCom, False)
      Produtos_Cadastro.cboUnidMedida.ListIndex = -1
      Dim kUnid As Integer
      For kUnid = 0 To Produtos_Cadastro.cboUnidMedida.ListCount - 1
          If Produtos_Cadastro.cboUnidMedida.List(kUnid) = sUnidadeCad Then
              Produtos_Cadastro.cboUnidMedida.ListIndex = kUnid: Exit For
          End If
      Next kUnid
      If Produtos_Cadastro.cboUnidMedida.ListIndex = -1 Then
          'unidade da XML nao existe na lista - usa UN como padrao
          For kUnid = 0 To Produtos_Cadastro.cboUnidMedida.ListCount - 1
              If Produtos_Cadastro.cboUnidMedida.List(kUnid) = "UN" Then
                  Produtos_Cadastro.cboUnidMedida.ListIndex = kUnid: Exit For
              End If
          Next kUnid
      End If
      Produtos_Cadastro.txtNCM.Text = item.NCM
      Produtos_Cadastro.txtCEST.Text = item.CEST

      ' CFOP e CST ja convertidos pelo regime
      Produtos_Cadastro.cboCFOP.ListIndex = -1
      For kUnid = 0 To Produtos_Cadastro.cboCFOP.ListCount - 1
          If Produtos_Cadastro.cboCFOP.List(kUnid) = sCFOPSaida Then
              Produtos_Cadastro.cboCFOP.ListIndex = kUnid: Exit For
          End If
      Next kUnid
      Produtos_Cadastro.cboCST.ListIndex = -1
      For kUnid = 0 To Produtos_Cadastro.cboCST.ListCount - 1
          If Produtos_Cadastro.cboCST.List(kUnid) = sICMSCST Then
              Produtos_Cadastro.cboCST.ListIndex = kUnid: Exit For
          End If
      Next kUnid

      ' ICMS
      Produtos_Cadastro.txtICMSAliquota.Text = FormatNumber(dICMSAliq, 2)
      Produtos_Cadastro.txtRedBCAliquota.Text = FormatNumber(dpRedBC, 2)

      ' ST
      Produtos_Cadastro.txtMVA.Text = FormatNumber(item.pMVAST, 2)
      Produtos_Cadastro.txtSTAliq.Text = FormatNumber(item.pICMSST, 2)
      Produtos_Cadastro.txtRedBCST.Text = FormatNumber(item.pRedBCST, 2)
      If item.modBC >= 0 And item.modBC <= 3 Then Produtos_Cadastro.cboModBC.ListIndex = item.modBC
      If item.modBCST >= 0 And item.modBCST <= 6 Then Produtos_Cadastro.cboModBCST.ListIndex = item.modBCST

      ' PIS / COFINS / IPI
      Produtos_Cadastro.txtPISCST.Text = sPISCST
      Produtos_Cadastro.txtPisAliquota.Text = FormatNumber(dPISAliq, 2)
      Produtos_Cadastro.txtCOFINSCST.Text = sCOFINSCST
      Produtos_Cadastro.txtCofinsAliquota.Text = FormatNumber(dCOFINSAliq, 2)
      Produtos_Cadastro.txtIPICST.Text = sIPICST
      Produtos_Cadastro.txtIPIAliquota.Text = FormatNumber(dIPIAliq, 2)

      ' Reforma Tributaria: selecionar combos pelo prefixo de 2 digitos
      Dim kM As Integer
      Dim sIBSM As String
      sIBSM = Left(item.IBSCBSCST & "  ", 2)
      If Trim(sIBSM) = "" Then sIBSM = "01"
      For kM = 0 To Produtos_Cadastro.cboIBSCBSCST.ListCount - 1
          If Left(Produtos_Cadastro.cboIBSCBSCST.List(kM), 2) = sIBSM Then
              Produtos_Cadastro.cboIBSCBSCST.ListIndex = kM: Exit For
          End If
      Next kM
      Dim sISM As String
      sISM = Left(item.ISCST & "  ", 2)
      If Trim(sISM) = "" Then sISM = "00"
      For kM = 0 To Produtos_Cadastro.cboISCST.ListCount - 1
          If Left(Produtos_Cadastro.cboISCST.List(kM), 2) = sISM Then
              Produtos_Cadastro.cboISCST.ListIndex = kM: Exit For
          End If
      Next kM

      ' Custo e margens
      Produtos_Cadastro.txtCusto.Text = Format(item.vUnCom / frac, "##,##0.00")
      Produtos_Cadastro.txtMargemVV.Text = "0,00%"
      Produtos_Cadastro.txtMargemVP.Text = "0,00%"
      Produtos_Cadastro.txtMargemAV.Text = "0,00%"
      Produtos_Cadastro.txtMargemAP.Text = "0,00%"
      Produtos_Cadastro.txtValorVV.Text = "0,00"
      Produtos_Cadastro.txtValorVP.Text = "0,00"
      Produtos_Cadastro.txtValorAV.Text = "0,00"
      Produtos_Cadastro.txtValorAP.Text = "0,00"
      Produtos_Cadastro.txtValorCX.Text = "0,00"

      Produtos_Cadastro.Show vbModal, Me

      ' Verificar se produto foi salvo (codigo maior que o anterior)
      Dim lNovoCod As Long
      lNovoCod = SQLExecutaRetorno("SELECT ISNULL(MAX(CODIGO),0) r FROM Produtos WHERE CODIGO > " & lMaxCodAnt, "r", 0)
      If lNovoCod > 0 Then
          If Not ExecutarVinculo(lNovoCod, frac) Then Exit Sub
          arrItens(iSelecionado).Vinculado = True
          arrItens(iSelecionado).IDProdVinculado = lNovoCod
          AtualizarItemLista iSelecionado
          AvancarParaProximo
          VerificarConclusao
      Else
          MsgBox "Produto nao salvo. Realize o vinculo manualmente apos o cadastro.", vbInformation
      End If
      Exit Sub
   End If

   'Sanitiza
   sDesc = Replace(Left(sDesc, 100), "'", "''")
   sEANCad = Left(Replace(sEANCad, "'", "''"), 14)

   'Obtem proximo codigo
   Dim novoCodigo As Long
   novoCodigo = SQLExecutaRetorno("SELECT ISNULL(MAX(Codigo),0)+1 r FROM Produtos", "r", 1)

   Dim sSQL As String
   sSQL = "INSERT INTO Produtos " & _
          "(codigo, ativo, destaque, USOCONSUMO, COMBUSTIVEL, MATERIAPRIMA, IMOBILIZADO, FRACIONADO, " & _
          " cod_barra, ean, descricao, fabricante, unid_medida, categoria, PRATELEIRA, " & _
          " quant_min, INF_ADICIONA, quant_estoque, ref, tamanho, " & _
          " ICMSCST, ICMSAliq, PISCST, PISALIQ, COFINSCST, COFINSALIQ, IPICST, IPIALIQ, pRedBc, " & _
          " NCM, CEST, CFOP, Alterado, PedirPeso, CODPROD_FRACAO, QUANT_FRACAO, " & _
          " pMVAST, pICMSST, pRedBCST, modBC, modBCST, " & _
          " IBSCBSCST, CBSpAliq, IBSUFpAliq, IBSMunpAliq, ISCST, ISpIS, ESTOQUE_FISCAL) " & _
          "VALUES (" & _
          novoCodigo & ", 1, 0, 0, 0, 0, 0, 0, " & _
          "'" & sEANCad & "', '" & sEANCad & "', '" & sDesc & "', '', '" & sUnidade & "', '', '', " & _
          "0, '', 0, '', '', " & _
          "'" & sICMSCST & "', " & FSQL(dICMSAliq) & ", " & _
          "'" & sPISCST & "', " & FSQL(dPISAliq) & ", " & _
          "'" & sCOFINSCST & "', " & FSQL(dCOFINSAliq) & ", " & _
          "'" & sIPICST & "', " & FSQL(dIPIAliq) & ", " & _
          FSQL(dpRedBC) & ", " & _
          "'" & item.NCM & "', '" & item.CEST & "', '" & sCFOPSaida & "', 0, 0, 0, 0, " & _
          FSQL(item.pMVAST) & ", " & FSQL(item.pICMSST) & ", " & FSQL(item.pRedBCST) & ", " & _
          item.modBC & ", " & item.modBCST & ", " & _
          "'" & item.IBSCBSCST & "', " & FSQL(item.CBSpAliq) & ", " & _
          FSQL(item.IBSUFpAliq) & ", " & FSQL(item.IBSMunpAliq) & ", " & _
          "'" & item.ISCST & "', " & FSQL(item.ISpIS) & ", 0)"

   Dim msgErro As String
   msgErro = SQLExecuta(sSQL)
   If Not Vazio(msgErro) Then
      MsgBox "Erro ao cadastrar produto: " & msgErro, vbCritical
      Exit Sub
   End If

   MsgBox "Produto criado com codigo " & novoCodigo & "." & vbCrLf & _
          "Verifique e complete o cadastro depois.", vbInformation

   If Not ExecutarVinculo(novoCodigo, frac) Then Exit Sub

   arrItens(iSelecionado).Vinculado = True
   arrItens(iSelecionado).IDProdVinculado = novoCodigo
   AtualizarItemLista iSelecionado

   AvancarParaProximo
   VerificarConclusao
End Sub

'==============================================================
'Converte unidade comercial do fornecedor para 2 chars maiusculo padrao.
'Se varejo=True, retorna sempre "UN".
Private Function ConverterUnidade(sUCom As String, bVarejo As Boolean) As String
   If bVarejo Then
      ConverterUnidade = "UN"
      Exit Function
   End If
   Dim sU As String
   Dim i As Integer
   sU = ""
   For i = 1 To Len(sUCom)
      Dim c As String
      c = Mid(UCase(sUCom), i, 1)
      If c >= "A" And c <= "Z" Then
         sU = sU & c
      Else
         Exit For
      End If
   Next i
   If Len(sU) = 0 Then sU = UCase(Left(sUCom, 2))
   If Len(sU) > 2 Then sU = Left(sU, 2)
   ConverterUnidade = sU
End Function

'==============================================================
'Executa o vinculo: salva em VinculoXMLProduto e atualiza EntradaEstoqueItens
'Retorna True se ok
Private Function ExecutarVinculo(IDProdSel As Long, frac As Double) As Boolean
   ExecutarVinculo = False
   If iSelecionado < 0 Then Exit Function

   Dim item As tItemXML
   item = arrItens(iSelecionado)

   Dim custoUnit As Double
   custoUnit = item.vUnTrib

   'EAN da embalagem
   Dim sEANEmb As String
   sEANEmb = item.sEAN
   If Vazio(sEANEmb) Then
      On Error Resume Next
      Dim rsE As New ADODB.Recordset
      RsOpen rsE, "SELECT EAN FROM EntradaEstoqueItens " & _
                  "WHERE CodigoNota = " & NumeroEntrada & _
                  "  AND Referencia = '" & Replace(item.cProd, "'", "''") & "'"
      If Err.Number = 0 Then
         If Not rsE.EOF Then sEANEmb = Trim(rsE!EAN & "")
      End If
      If rsE.State = 1 Then rsE.Close
      Err.Clear
      On Error GoTo 0
   End If

   'EAN do produto interno
   Dim sEANProd As String
   sEANProd = Trim(SQLExecutaRetorno("SELECT ISNULL(EAN,'') r FROM Produtos WHERE Codigo = " & IDProdSel, "r", ""))

   'Unidade de medida interna
   Dim sUnidMedida As String
   sUnidMedida = Trim(SQLExecutaRetorno("SELECT ISNULL(UNID_MEDIDA,'') r FROM Produtos WHERE Codigo = " & IDProdSel, "r", ""))

   'IDFornecedor
   Dim IDForn As Long
   IDForn = SQLExecutaRetorno("SELECT CodigoCorrentista FROM EntradaEstoque WHERE CodigoNota = " & NumeroEntrada, "CodigoCorrentista", 0)

   'Verifica se o produto interno ja esta vinculado a outro cProd deste fornecedor
   Dim rOutroVinc As ADODB.Recordset
   RsOpen rOutroVinc, "SELECT TOP 1 cProd, xProd, EANEmbalagem FROM VinculoXMLProduto " & _
                  "WHERE IDFornecedor = " & IDForn & _
                  "  AND IDProduto = " & IDProdSel & _
                  "  AND cProd <> '" & Replace(item.cProd, "'", "''") & "'"
   If Not rOutroVinc.EOF Then
      Dim sOutroDesc As String, sOutroEAN As String
      sOutroDesc = Trim(rOutroVinc!xProd & "")
      sOutroEAN = Trim(rOutroVinc!EANEmbalagem & "")
      If rOutroVinc.State <> 0 Then rOutroVinc.Close

      Dim respAlerta As Integer
      respAlerta = MsgBox("Aviso: ESTE PRODUTO JA FOI USADO!" & vbCrLf & vbCrLf & _
             "Voce nao pode vincular este produto porque ele ja esta associado a outro produto da nota fiscal (Produto: " & sOutroDesc & ", EAN: " & sOutroEAN & ")." & vbCrLf & vbCrLf & _
             "O que fazer agora?" & vbCrLf & _
             "1. Verifique a sua lista de produtos." & vbCrLf & _
             "2. Encontre o produto que foi vinculado errado e desfaca esse vinculo." & vbCrLf & _
             "3. Depois, tente vincular este produto novamente." & vbCrLf & vbCrLf & _
             "Deseja que eu encontre o vinculo desse produto anterior?", _
             vbExclamation + vbYesNo, "ALERTA!")

      If respAlerta = vbYes Then
         Load VinculoXMLProduto_Consulta
         VinculoXMLProduto_Consulta.sEANInicial = sOutroEAN
         VinculoXMLProduto_Consulta.sFornecedorInicial = ""
         VinculoXMLProduto_Consulta.bBuscarCompra = True
         VinculoXMLProduto_Consulta.lNotaOrigem = NumeroEntrada
         VinculoXMLProduto_Consulta.AplicarFiltroInicial
         VinculoXMLProduto_Consulta.Show vbModal, Me
         Unload VinculoXMLProduto_Consulta
         RecarregarStatusItens
      End If

      Exit Function
   End If
   If rOutroVinc.State <> 0 Then rOutroVinc.Close

   'INSERT ou UPDATE em VinculoXMLProduto
   Dim qtdExiste As Long
   qtdExiste = SQLExecutaRetorno("SELECT COUNT(*) r FROM VinculoXMLProduto " & _
                                 "WHERE IDFornecedor = " & IDForn & _
                                 "  AND cProd = '" & Replace(item.cProd, "'", "''") & "'", "r", 0)
   Dim sSQL As String
   If qtdExiste = 0 Then
      sSQL = "INSERT INTO VinculoXMLProduto " & _
             "(IDFornecedor, cProd, EANEmbalagem, xProd, uCom, QuantidadeComercial, ValorUnitarioComercializacao, " & _
             "IDProduto, EANProduto, UNID_MEDIDA, Fracionamento, CustoUnitario, DataAtualizacao) " & _
             "VALUES (" & _
             IDForn & ", " & _
             "'" & Replace(item.cProd, "'", "''") & "', " & _
             "'" & sEANEmb & "', " & _
             "'" & Replace(item.Nome, "'", "''") & "', " & _
             "'" & item.uCom & "', " & _
             FSQL(item.qCom) & ", " & _
             FSQL(item.vUnCom) & ", " & _
             IDProdSel & ", " & _
             "'" & sEANProd & "', " & _
             "'" & sUnidMedida & "', " & _
             FSQL(frac) & ", " & _
             FSQL(custoUnit) & ", GETDATE())"
   Else
      sSQL = "UPDATE VinculoXMLProduto SET " & _
             "EANEmbalagem = '" & sEANEmb & "', " & _
             "xProd = '" & Replace(item.Nome, "'", "''") & "', " & _
             "uCom = '" & item.uCom & "', " & _
             "QuantidadeComercial = " & FSQL(item.qCom) & ", " & _
             "ValorUnitarioComercializacao = " & FSQL(item.vUnCom) & ", " & _
             "IDProduto = " & IDProdSel & ", " & _
             "EANProduto = '" & sEANProd & "', " & _
             "UNID_MEDIDA = '" & sUnidMedida & "', " & _
             "Fracionamento = " & FSQL(frac) & ", " & _
             "CustoUnitario = " & FSQL(custoUnit) & ", " & _
             "DataAtualizacao = GETDATE() " & _
             "WHERE IDFornecedor = " & IDForn & _
             "  AND cProd = '" & Replace(item.cProd, "'", "''") & "'"
   End If

   Dim msgErro As String
   msgErro = SQLExecuta(sSQL)
   If Not Vazio(msgErro) Then
      MsgBox "Erro ao salvar v" & Chr(237) & "nculo: " & msgErro, vbCritical
      Exit Function
   End If

   'Atualiza EANCaixa e Fracionamento em Produtos
   SQLExecuta "UPDATE Produtos SET EANCaixa = '" & sEANEmb & "', " & _
              "Fracionamento = " & FSQL(frac) & " WHERE Codigo = " & IDProdSel

   'Vincula CodigoProduto em EntradaEstoqueItens (dados brutos da XML preservados)
   sSQL = "UPDATE EntradaEstoqueItens SET " & _
          "CodigoProduto = " & IDProdSel & " " & _
          "WHERE CodigoNota = " & NumeroEntrada & _
          "  AND Referencia = '" & Replace(item.cProd, "'", "''") & "' " & _
          "  AND (CodigoProduto = 0 OR CodigoProduto IS NULL)"
   msgErro = SQLExecuta(sSQL)
   If Not Vazio(msgErro) Then
      MsgBox "Erro ao atualizar item na entrada: " & msgErro, vbCritical
      Exit Function
   End If

   ExecutarVinculo = True
End Function

'==============================================================
Private Sub AvancarParaProximo()
   'Seleciona o proximo item pendente na lista
   Dim k As Integer
   For k = 0 To iTotalItens - 1
      If Not arrItens(k).Vinculado Then
         lstItens.Row = k
         lstItens_Click
         Exit Sub
      End If
   Next k
End Sub

'==============================================================
Private Sub VerificarConclusao()
   Dim pendentes As Integer
   Dim k As Integer
   For k = 0 To iTotalItens - 1
      If Not arrItens(k).Vinculado Then pendentes = pendentes + 1
   Next k
   If pendentes = 0 Then
      MsgBox "Todos os " & iTotalItens & " produto(s) foram vinculados!", vbInformation
   End If
End Sub

'==============================================================
Private Sub cmdDesvincular_Click()
   If iSelecionado < 0 Then
      MsgBox "Selecione um item da lista.", vbExclamation
      Exit Sub
   End If
   If Not arrItens(iSelecionado).Vinculado Then
      MsgBox "Este item nao possui vinculo para desfazer.", vbExclamation
      Exit Sub
   End If
   Dim lAdicionada As Long
   lAdicionada = SQLExecutaRetorno("SELECT COUNT(*) r FROM EntradaEstoqueItens " & _
                                  "WHERE CodigoNota = " & NumeroEntrada & _
                                  " AND Referencia = '" & Replace(arrItens(iSelecionado).cProd, "'", "''") & "'" & _
                                  " AND Adicionada = 1", "r", 0)
   If lAdicionada > 0 Then
      MsgBox "Esse produto ja foi adicionado ao seu estoque!" & vbCrLf & _
             "Para aceitar desvincular, voce precisa remove-lo da entrada de itens.", _
             vbExclamation, "Operacao nao permitida"
      Exit Sub
   End If

   Dim item As tItemXML
   item = arrItens(iSelecionado)

   Dim IDForn As Long
   IDForn = SQLExecutaRetorno("SELECT CodigoCorrentista FROM EntradaEstoque WHERE CodigoNota = " & NumeroEntrada, "CodigoCorrentista", 0)

   'Le fracionamento e dados do produto interno vinculado antes de excluir
   Dim dFrac As Double
   dFrac = SQLExecutaRetorno("SELECT ISNULL(Fracionamento,1) r FROM VinculoXMLProduto " & _
                             "WHERE IDFornecedor = " & IDForn & _
                             "  AND cProd = '" & Replace(item.cProd, "'", "''") & "'", "r", 1)
   If dFrac <= 0 Then dFrac = 1

   Dim sDescInt As String, sEANInt As String
   Dim rProdInt As ADODB.Recordset
   RsOpen rProdInt, "SELECT ISNULL(DESCRICAO,'') AS DESCRICAO, ISNULL(EAN,'') AS EAN " & _
                    "FROM Produtos WHERE Codigo = " & item.IDProdVinculado
   sDescInt = "": sEANInt = ""
   If Not rProdInt.EOF Then
      sDescInt = Trim(rProdInt!DESCRICAO & "")
      sEANInt = Trim(rProdInt!EAN & "")
   End If
   If rProdInt.State <> 0 Then rProdInt.Close

   Dim sEANForn As String
   sEANForn = IIf(Vazio(item.sEAN), "(sem EAN)", item.sEAN)
   If Vazio(sEANInt) Then sEANInt = "(sem EAN)"

   If MsgBox("DESFAZER ESTE VINCULO?" & vbCrLf & _
             "Voce esta separando o produto do fornecedor do seu produto interno." & vbCrLf & vbCrLf & _
             "- Item do Fornecedor: " & item.Nome & ", EAN: " & sEANForn & vbCrLf & _
             "- Seu Produto Interno: " & sDescInt & ", EAN: " & sEANInt & vbCrLf & vbCrLf & _
             "ATENCAO: Isso vai desfazer o vinculo deste item nesta nota fiscal e tambem " & _
             "impedir que esse codigo do fornecedor continue reconhecendo esse produto " & _
             "automaticamente nas proximas entradas. Nenhuma outra nota antiga sera alterada.", _
             vbQuestion + vbYesNo + vbDefaultButton2, "Confirmar Desvinculo") = vbNo Then Exit Sub

   'Limpa campos do produto (mantem dados do XML)
   Dim msgErro As String
   msgErro = SQLExecuta("UPDATE VinculoXMLProduto SET " & _
                        "IDProduto = 0, EANProduto = '', Fracionamento = 1, " & _
                        "CustoUnitario = 0, DataAtualizacao = GETDATE() " & _
                        "WHERE IDFornecedor = " & IDForn & _
                        "  AND cProd = '" & Replace(item.cProd, "'", "''") & "'")
   If Not Vazio(msgErro) Then
      MsgBox "Erro ao desvincular: " & msgErro, vbCritical
      Exit Sub
   End If

   'Reverte CodigoProduto e quantidades na entrada
   Dim sSQL As String
   If dFrac <> 1 Then
      sSQL = "UPDATE EntradaEstoqueItens SET " & _
             "CodigoProduto = 0, " & _
             "QuantidadeComercial = QuantidadeComercial / " & FSQL(dFrac) & ", " & _
             "ValorUnitarioComercializacao = ValorUnitarioComercializacao * " & FSQL(dFrac) & " " & _
             "WHERE CodigoNota = " & NumeroEntrada & _
             "  AND Referencia = '" & Replace(item.cProd, "'", "''") & "'"
   Else
      sSQL = "UPDATE EntradaEstoqueItens SET CodigoProduto = 0 " & _
             "WHERE CodigoNota = " & NumeroEntrada & _
             "  AND Referencia = '" & Replace(item.cProd, "'", "''") & "'"
   End If
   msgErro = SQLExecuta(sSQL)
   If Not Vazio(msgErro) Then
      MsgBox "Aviso ao reverter quantidades: " & msgErro, vbExclamation
   End If

   arrItens(iSelecionado).Vinculado = False
   arrItens(iSelecionado).IDProdVinculado = 0
   AtualizarItemLista iSelecionado
   cmdBuscar_Click
   MsgBox "Vinculo desfeito com sucesso.", vbInformation
   AtualizarBotoes
End Sub

Private Sub cmdAlterar_Click()
   Dim idxP As Integer
   idxP = lstProdutos.Row + 1
   If UBound(arrIDProduto) < idxP Then Exit Sub
   Dim lCodProd As Long
   lCodProd = arrIDProduto(idxP)
   If lCodProd <= 0 Then Exit Sub

   Load Produtos_Cadastro
   Produtos_Cadastro.SSTab1.Tab = 0
   Produtos_Cadastro.EditarProduto lCodProd
   Produtos_Cadastro.Show vbModal, Me
   Unload Produtos_Cadastro

   ' Recarrega lstProdutos para exibir dados atualizados
   cmdBuscar_Click
End Sub

'==============================================================
Private Sub cmdEncerrar_Click()
   Dim pendentes As Integer
   Dim k As Integer
   For k = 0 To iTotalItens - 1
      If Not arrItens(k).Vinculado Then pendentes = pendentes + 1
   Next k
   If pendentes > 0 Then
      If MsgBox(pendentes & " produto(s) ainda sem v" & Chr(237) & "nculo." & vbCrLf & _
                "Deseja encerrar mesmo assim?", vbQuestion + vbYesNo, "Pendentes") = vbNo Then
         Exit Sub
      End If
   End If
   Unload Me
End Sub

'==============================================================
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
   'Permite fechar por codigo (UnloadMode=1) sem restricao
   If UnloadMode = vbFormCode Then Exit Sub

   Dim pendentes As Integer
   Dim k As Integer
   For k = 0 To iTotalItens - 1
      If Not arrItens(k).Vinculado Then pendentes = pendentes + 1
   Next k
   If pendentes > 0 Then
      If MsgBox(pendentes & " produto(s) ainda sem v" & Chr(237) & "nculo." & vbCrLf & _
                "Deseja fechar mesmo assim?", vbQuestion + vbYesNo, "Pendentes") = vbNo Then
         Cancel = True
      End If
   End If
End Sub

'==============================================================
Private Sub Form_Unload(Cancel As Integer)
   If Not TbBusca Is Nothing Then
      If TbBusca.State = 1 Then TbBusca.Close
      Set TbBusca = Nothing
   End If
End Sub

'==============================================================
'Limpa o FlexGrid de produtos (equivalente a lstProdutos.Clear)
Private Sub LimparProdutos()
   iProdSelecionado = -1
   lstProdutos.rows = 1
   lstProdutos.Row = 0
   Dim jcL As Integer
   For jcL = 0 To lstProdutos.Cols - 1
      lstProdutos.Col = jcL
      lstProdutos.Text = ""
      lstProdutos.CellForeColor = lstProdutos.ForeColor
      lstProdutos.CellBackColor = lstProdutos.BackColor
   Next jcL
End Sub

'Atualiza o Enabled dos botoes conforme o estado atual da selecao
'  cmdVincular   : item pendente  E produto selecionado em lstProdutos
'  cmdDesvincular: item vinculado E produto selecionado em lstProdutos
'  cmdCadastrar  : item pendente  (independe de lstProdutos)
Private Sub AtualizarBotoes()
   Dim bTemItem   As Boolean   'lstItens tem item valido selecionado
   Dim bVinculado As Boolean   'item selecionado ja possui vinculo
   Dim bTemProd   As Boolean   'lstProdutos tem produto valido selecionado

   bTemItem = (iSelecionado >= 0)
   If bTemItem Then bVinculado = arrItens(iSelecionado).Vinculado

   Dim idxP As Integer
   bTemProd = False
   If iProdSelecionado >= 0 Then
      idxP = iProdSelecionado + 1
      If UBound(arrIDProduto) >= idxP Then
         bTemProd = (arrIDProduto(idxP) > 0)
      End If
   End If

   cmdVincular.Enabled = bTemItem And (Not bVinculado) And bTemProd
   cmdDesvincular.Enabled = bTemItem And bVinculado And bTemProd
   cmdCadastrar.Enabled = bTemItem And (Not bVinculado)
   cmdAlterar.Enabled = bTemProd
End Sub

'Adiciona uma linha ao FlexGrid de produtos (equivalente a lstProdutos.AddItem)
Private Sub AdicionarProduto(sCodigo As String, sNome As String, sUnid As String, sEAN As String)
   If lstProdutos.TextMatrix(0, 0) = "" Then
      lstProdutos.Row = 0
   Else
      lstProdutos.rows = lstProdutos.rows + 1
      lstProdutos.Row = lstProdutos.rows - 1
   End If
   Dim jcAP As Integer
   For jcAP = 0 To 3
      lstProdutos.Col = jcAP
      lstProdutos.CellForeColor = lstProdutos.ForeColor
      lstProdutos.CellBackColor = lstProdutos.BackColor
   Next jcAP
   lstProdutos.Col = 0: lstProdutos.Text = sCodigo
   lstProdutos.Col = 1: lstProdutos.Text = sNome
   lstProdutos.Col = 2: lstProdutos.Text = sUnid
   lstProdutos.Col = 3: lstProdutos.Text = sEAN
End Sub
