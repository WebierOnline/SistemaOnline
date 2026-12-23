VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form Entrada_Precificacao 
   Caption         =   "Precificação da Nota"
   ClientHeight    =   7500
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7500
   ScaleWidth      =   15000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin MSFlexGridLib.MSFlexGrid Grid 
      Height          =   6600
      Left            =   60
      TabIndex        =   0
      Top             =   480
      Width           =   14880
      _ExtentX        =   26247
      _ExtentY        =   11642
      _Version        =   393216
      Rows            =   3
      Cols            =   12
      FixedRows       =   2
      FixedCols       =   0
      BackColorBkg    =   -2147483633
      MergeCells      =   1
      Appearance      =   0
   End
   Begin VB.Label lblLegenda 
      Caption         =   "Lucro % = margem sobre o custo gravada na entrada. Vermelho = lucro negativo. Linha cinza escura = item ainda sem preço (não adicionado ao estoque). Esc fecha."
      Height          =   255
      Left            =   60
      TabIndex        =   2
      Top             =   7170
      Width           =   14880
   End
   Begin VB.Label lblTitulo 
      Caption         =   "Nota"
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
      Left            =   60
      TabIndex        =   1
      Top             =   90
      Width           =   14880
   End
End
Attribute VB_Name = "Entrada_Precificacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Precificacao da nota: para cada produto da entrada mostra o custo e o lucro % / valor de venda gravados em
'Produtos_Precos (COD_ENTRADA = EntradaEstoque.Cod_entrada), para ver a margem atribuida a cada item.
'Abrir SEMPRE por Mostrar(CodigoNota): o Load do VB6 dispara Form_Load antes do caller setar propriedades.

Private mCodNota As Long

Public Sub Mostrar(ByVal lCodNota As Long)
   mCodNota = lCodNota
   Load Me
   'mesma largura e posicao horizontal do form pai (Entrada_Estoque)
   Me.Left = Entrada_Estoque.Left
   Me.Width = Entrada_Estoque.Width
   Me.Top = Entrada_Estoque.Top + 900
   AjustarDescricao
   Carregar
   Me.Show vbModal
   Unload Me
End Sub

Private Sub Form_Load()
   ConfigurarGrid
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyEscape Then Unload Me
End Sub

Private Sub Form_Resize()
   If Me.WindowState = vbMinimized Then Exit Sub
   If Me.ScaleWidth < 3000 Or Me.ScaleHeight < 2000 Then Exit Sub
   lblTitulo.Width = Me.ScaleWidth - 120
   Grid.Width = Me.ScaleWidth - 120
   Grid.Height = Me.ScaleHeight - Grid.Top - 420
   lblLegenda.Top = Me.ScaleHeight - 330
   lblLegenda.Width = Me.ScaleWidth - 120
   AjustarDescricao
End Sub

'DESCRICAO ocupa todo o espaco que sobra da grade
Private Sub AjustarDescricao()
Dim i As Long, lSoma As Long
   For i = 0 To Grid.Cols - 1
      If i <> 1 Then lSoma = lSoma + Grid.ColWidth(i)
   Next
   lSoma = Grid.Width - lSoma - 320   'borda e barra de rolagem
   If lSoma < 2000 Then lSoma = 2000
   Grid.ColWidth(1) = lSoma
End Sub

Private Sub ConfigurarGrid()
Dim i As Long
With Grid
   .Redraw = False
   .Clear
   .FixedRows = 2
   .FixedCols = 0
   .Cols = 12
   .Rows = 3
   .MergeCells = 1
   .MergeRow(0) = True
   .WordWrap = False
   
   .ColWidth(0) = 1450
   .ColWidth(1) = 3300
   .ColWidth(2) = 850
   For i = 3 To 10
      .ColWidth(i) = IIf(i Mod 2 = 1, 950, 1000)
   Next
   .ColWidth(11) = 1000
   
   'linha 0: grupos (celulas iguais e vizinhas se juntam); linha 1: colunas
   .TextMatrix(0, 3) = "VAREJO À VISTA":  .TextMatrix(0, 4) = "VAREJO À VISTA"
   .TextMatrix(0, 5) = "VAREJO À PRAZO":  .TextMatrix(0, 6) = "VAREJO À PRAZO"
   .TextMatrix(0, 7) = "ATACADO À VISTA": .TextMatrix(0, 8) = "ATACADO À VISTA"
   .TextMatrix(0, 9) = "ATACADO À PRAZO": .TextMatrix(0, 10) = "ATACADO À PRAZO"
   .TextMatrix(1, 0) = "COD. BARRA"
   .TextMatrix(1, 1) = "DESCRIÇÃO"
   .TextMatrix(1, 2) = "CUSTO"
   For i = 3 To 9 Step 2
      .TextMatrix(1, i) = "LUCRO %"
      .TextMatrix(1, i + 1) = "VALOR"
   Next
   .TextMatrix(1, 11) = "CAIXA"
   
   For i = 0 To .Cols - 1
      .Row = 0: .Col = i: .CellFontBold = True: .CellAlignment = flexAlignCenterCenter
      .Row = 1: .Col = i: .CellFontBold = True: .CellAlignment = flexAlignCenterCenter
   Next
   
   .ColAlignment(0) = flexAlignLeftCenter
   .ColAlignment(1) = flexAlignLeftCenter
   For i = 2 To 11
      .ColAlignment(i) = flexAlignRightCenter
   Next
   .Redraw = True
End With
End Sub

Private Function Num(ByVal f As ADODB.Field) As String
   If IsNull(f.Value) Then
      Num = ""
   Else
      Num = Format(CDbl(f.Value), "#,##0.00")
   End If
End Function

Private Function Txt(ByVal f As ADODB.Field) As String
   If IsNull(f.Value) Then Txt = "" Else Txt = Trim$(CStr(f.Value))
End Function

Private Sub Carregar()
Dim r As ADODB.Recordset, s As String, i As Long, j As Long, bSemPreco As Boolean
Dim sCusto As String, sCaixa As String, nItens As Long
On Error GoTo erro

lblTitulo.Caption = "Nota " & Format$(Val(CStr(SQLExecutaRetorno("SELECT NumeroNota AS r FROM EntradaEstoque WHERE CodigoNota = " & mCodNota, "r", 0))), "000000") & _
                    "  -  " & CStr(SQLExecutaRetorno("SELECT RazaoSocial AS r FROM EntradaEstoque WHERE CodigoNota = " & mCodNota, "r", ""))

s = "SELECT i.Item, ISNULL(NULLIF(p.COD_BARRA, ''), ISNULL(i.EAN, '')) AS CodBarra, " & _
    "ISNULL(p.DESCRICAO, i.NomeProduto) AS Descricao, i.ValorUnitarioComercializacao AS CustoNF, " & _
    "pp.CODIGO AS CodPreco, pp.CUSTO, pp.MARGEM_VV, pp.VALOR_VV, pp.MARGEM_VP, pp.VALOR_VP, " & _
    "pp.MARGEM_AV, pp.VALOR_AV, pp.MARGEM_AP, pp.VALOR_AP, pp.VALOR_CX " & _
    "FROM EntradaEstoque e " & _
    "INNER JOIN EntradaEstoqueItens i ON i.CodigoNota = e.CodigoNota " & _
    "LEFT JOIN produtos p ON p.CODIGO = i.CodigoProduto " & _
    "LEFT JOIN Produtos_Precos pp ON pp.COD_ENTRADA = e.Cod_entrada AND pp.COD_PRODUTO = i.CodigoProduto " & _
    "AND pp.CODIGO = (SELECT MAX(x.CODIGO) FROM Produtos_Precos x WHERE x.COD_ENTRADA = e.Cod_entrada AND x.COD_PRODUTO = i.CodigoProduto) " & _
    "WHERE e.CodigoNota = " & mCodNota & " ORDER BY i.Item"
RsOpen r, s

With Grid
   .Redraw = False
   .Rows = 3   'linha 2 em branco: removida no fim se houver itens
   If Not r Is Nothing Then
      Do While Not r.EOF
         bSemPreco = IsNull(r("CodPreco").Value)
         If bSemPreco Then sCusto = Num(r("CustoNF")) Else sCusto = Num(r("CUSTO"))
         sCaixa = Num(r("VALOR_CX"))
         If Val(Replace(sCaixa, ",", ".")) = 0 Then sCaixa = ""
         .AddItem Txt(r("CodBarra")) & vbTab & Txt(r("Descricao")) & vbTab & sCusto & vbTab & _
                  Num(r("MARGEM_VV")) & vbTab & Num(r("VALOR_VV")) & vbTab & _
                  Num(r("MARGEM_VP")) & vbTab & Num(r("VALOR_VP")) & vbTab & _
                  Num(r("MARGEM_AV")) & vbTab & Num(r("VALOR_AV")) & vbTab & _
                  Num(r("MARGEM_AP")) & vbTab & Num(r("VALOR_AP")) & vbTab & sCaixa
         nItens = nItens + 1
         For j = 0 To .Cols - 1
            .Row = .Rows - 1
            .Col = j
            .CellBackColor = IIf(nItens Mod 2 = 0, &HE0E0E0, &HFFFFFF)
            If bSemPreco Then
               .CellForeColor = &H808080
            ElseIf j = 3 Or j = 5 Or j = 7 Or j = 9 Then
               'lucro negativo em vermelho
               If Not IsNull(r(IIf(j = 3, "MARGEM_VV", IIf(j = 5, "MARGEM_VP", IIf(j = 7, "MARGEM_AV", "MARGEM_AP")))).Value) Then
                  If CDbl(r(IIf(j = 3, "MARGEM_VV", IIf(j = 5, "MARGEM_VP", IIf(j = 7, "MARGEM_AV", "MARGEM_AP")))).Value) < 0 Then
                     .CellForeColor = &HC0&
                     .CellFontBold = True
                  End If
               End If
            End If
         Next
         r.MoveNext
      Loop
      r.Close
   End If
   If .Rows > 3 Then .RemoveItem 2   'tira a linha em branco do inicio
   .Redraw = True
End With
Set r = Nothing
Exit Sub

erro:
Dim sErro As String
sErro = Err.Description
Grid.Redraw = True
MsgBox "Erro ao carregar a precificação: " & sErro, vbCritical
End Sub
