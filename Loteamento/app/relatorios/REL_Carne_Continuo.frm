VERSION 5.00
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.4#0"; "ReportX.ocx"
Begin VB.Form REL_Carne_Continuo 
   Caption         =   "Promissórias"
   ClientHeight    =   3480
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   ScaleHeight     =   6.138
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   20.77
   StartUpPosition =   3  'Windows Default
   Begin ReportX.ReportMain Relatorio 
      Height          =   480
      Left            =   0
      TabIndex        =   1
      Top             =   3000
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Divisao         =   2
      Regua           =   -1  'True
      Escala          =   7
      Titulo          =   ""
      Registrado      =   0   'False
   End
   Begin ReportX.ReportSection ReportSection1 
      Align           =   1  'Align Top
      Height          =   2985
      Left            =   0
      Top             =   0
      Width           =   11775
      _ExtentX        =   20770
      _ExtentY        =   5265
      Begin ReportX.ReportField lblLoja1 
         Height          =   240
         Left            =   240
         TabIndex        =   0
         Top             =   600
         Width           =   2010
         _ExtentX        =   3545
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblCliente1 
         Height          =   240
         Left            =   180
         TabIndex        =   2
         Top             =   1020
         Width           =   4110
         _ExtentX        =   7250
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblDuplicata1 
         Height          =   240
         Left            =   240
         TabIndex        =   3
         Top             =   1380
         Width           =   2010
         _ExtentX        =   3545
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblVenc1 
         Height          =   240
         Left            =   240
         TabIndex        =   4
         Top             =   1740
         Width           =   2010
         _ExtentX        =   3545
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblPrest1 
         Height          =   240
         Left            =   2280
         TabIndex        =   5
         Top             =   1740
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblVlrPrest1 
         Height          =   240
         Left            =   240
         TabIndex        =   6
         Top             =   2100
         Width           =   2010
         _ExtentX        =   3545
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblEnc1 
         Height          =   240
         Left            =   2280
         TabIndex        =   7
         Top             =   2100
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblVlrPago 
         Height          =   240
         Left            =   240
         TabIndex        =   8
         Top             =   2460
         Width           =   2010
         _ExtentX        =   3545
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblLoja2 
         Height          =   240
         Left            =   5880
         TabIndex        =   9
         Top             =   1080
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblCliente2 
         Height          =   240
         Left            =   5880
         TabIndex        =   10
         Top             =   420
         Width           =   4110
         _ExtentX        =   7250
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblDuplicata2 
         Height          =   240
         Left            =   8460
         TabIndex        =   11
         Top             =   1500
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblVenc2 
         Height          =   240
         Left            =   5940
         TabIndex        =   12
         Top             =   1500
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblPrest2 
         Height          =   240
         Left            =   7380
         TabIndex        =   13
         Top             =   1500
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblVlrPrest2 
         Height          =   240
         Left            =   8460
         TabIndex        =   14
         Top             =   1860
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblEnc2 
         Height          =   240
         Left            =   7440
         TabIndex        =   15
         Top             =   1860
         Width           =   870
         _ExtentX        =   1535
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblVlrPago2 
         Height          =   240
         Left            =   6000
         TabIndex        =   16
         Top             =   1860
         Width           =   1410
         _ExtentX        =   2487
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblEndereco2 
         Height          =   240
         Left            =   5880
         TabIndex        =   17
         Top             =   720
         Width           =   4110
         _ExtentX        =   7250
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblCodigo2 
         Height          =   240
         Left            =   7380
         TabIndex        =   18
         Top             =   1080
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
      Begin ReportX.ReportField lblVendedor2 
         Height          =   240
         Left            =   8460
         TabIndex        =   19
         Top             =   1080
         Width           =   1530
         _ExtentX        =   2699
         _ExtentY        =   423
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         AlinhamentoVertical=   1
      End
   End
End
Attribute VB_Name = "REL_Carne_Continuo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsCliente As Recordset
Dim rsPedidos As Recordset
Dim rsParcelas As Recordset
Dim Cod_Pedido As Integer

Public Sub loadPromissoria(Pedido As Integer, PARCELA As Integer)
   'colocar o nome da maquina na barra de status
   Dim var_Impressora As String
   Dim oIni As Ini
   Dim totalRegistros As Long
   
   Set oIni = New Ini
   oIni.Arquivo = appPathApp & "config.ini"
   var_Impressora = oIni.LerTexto("DADOS_IMPRESSORA", "impressora")
   Set oIni = Nothing
   
   Cod_Pedido = Pedido
   
   Set rsPedidos = dbData.OpenRecordset("SELECT * FROM pedidos WHERE (cod_pedido = " & Pedido & ");")
   Set rsCliente = dbData.OpenRecordset("SELECT * FROM cliente WHERE (codigo = " & rsPedidos("cod_cliente") & ");")
   
   If PARCELA = 0 Then
      Set rsParcelas = dbData.OpenRecordset("SELECT * FROM parcelas WHERE (cod_pedido = " & Pedido & ");")
   Else
      Set rsParcelas = dbData.OpenRecordset("SELECT * FROM parcelas WHERE (cod_pedido = " & Pedido & ") AND (numero = " & PARCELA & ");", totalRegistros)
   End If
   
   Relatorio.NumeroRegistros = totalRegistros
   Relatorio.NomeImpressora = var_Impressora
   Relatorio.Ativar
End Sub

Private Sub Rpx_MsgErro(Numero As Long)
   Dim Msg As String
   
   If Numero < 0 Then
      ' Mensagens de erro previstas
      Select Case Numero - vbObjectError
         Case 1001: Msg = "É necessário existir uma impressora instalada no Windows"
         Case 1002: Msg = "Não há registros a imprimir"
         Case 1003: Msg = "Não foi definida a seção de detalhe do relatório"
         Case 1004: Msg = "A configuração das seções de grupos está incorreta"
         Case 1005: Msg = "Foi definido um cursor do tipo Forward-Only para o recordset do relatório."
         Case 1006: Msg = "A página configurada para o relatório não possuí espaço suficiente para a impressão"
         Case 1007: Msg = "Já existe um relatório em andamento"
      End Select
      
      ShowMsg Msg, vbInformation
   Else
      ' Mensagens não previstas. Isso pode significar um erro
      ' interno no ReportX. Se isso acontecer, por favor reporte isso
      ' através de e-mail para ser corrigido.
      ShowMsg "Erro não previsto:" & Numero & vbCrLf & Error(Numero) & _
         IIf(Err.Number <> 0, vbCrLf + Err.Description, ""), vbCritical
   End If
End Sub

Private Sub Relatorio_Erro(ByVal Numero As Long)
   Rpx_MsgErro Numero
End Sub

Private Sub Relatorio_ImprimiuRegistro(Cancelar As Boolean)
   If Not rsParcelas.EOF Then rsParcelas.MoveNext
End Sub

Private Sub Relatorio_IniciarSecao(ByVal Secao As ReportX.TSecao, ByVal Ordem As Byte)

   If Not rsParcelas.EOF Then
      lblLoja1.Caption = "0001"
      lblCliente1.Caption = rsCliente!NOME
      lblDuplicata1.Caption = Format(Cod_Pedido, "00000") & "/" & Format(rsParcelas!Numero, "00")
      lblVenc1.Caption = Format(rsParcelas!Data, "dd/mm/yy")
      lblPrest1.Caption = Format(rsParcelas!Numero, "00")
      lblVlrPrest1.Caption = Format(rsParcelas!Valor, "##,##0.00")
      
      lblLoja2.Caption = "0001"
      lblCliente2.Caption = rsCliente!NOME
      lblEndereco2.Caption = rsCliente![ENDERECO] & " , " & rsCliente!BAIRRO
      lblDuplicata2.Caption = Format(Cod_Pedido, "00000") & "/" & Format(rsParcelas!Numero, "00")
      lblVenc2.Caption = Format(rsParcelas!Data, "dd/mm/yy")
      lblPrest2.Caption = Format(rsParcelas!Numero, "00")
      lblVlrPrest2.Caption = Format(rsParcelas!Valor, "##,##0.00")
      
      'txtParcela.Caption = rsParcelas!Valor
      
      'Aqui é as data de vencimento
      'txtData.Caption = LCase(NumeroExtenso(Format(rsParcelas!Data, "dd"), False)) & " de " & LCase(Format(rsParcelas!Data, "MMMM")) & " de " & Format(rsParcelas!Data, "yyyy")
      
      'Descomente aqui caso as data lá seja a data atual
      'txtData.Caption = UCase(numeroExtenso(Format(Date, "dd"), False)) & " de " & UCase(Format(Date, "MMMM")) & " de " & Format(Date, "yyyy")
      
      'txtValor.Caption = NumeroExtenso(rsParcelas!Valor)
      
      'DADOS DO CLIENTE
      'txtVencimento.Caption = Format(rsParcelas!Data, "dd/mm/yy")
      'txtEmissao.Caption = Format(Date, "dd/mm/yyyy")
      'txtEmitente.Caption = rsCliente!NOME
      'txtCPF.Caption = IIf(IsNull(rsCliente!cpf) = True, "", rsCliente!cpf)
      'txtEndereco.Caption = rsCliente![ENDERECO] & " , " & rsCliente!BAIRRO
   End If
End Sub
