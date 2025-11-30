VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPedidosLista 
   Caption         =   "Lista de pedidos"
   ClientHeight    =   8820
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13080
   Icon            =   "PedidosLista.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8820
   ScaleWidth      =   13080
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text1 
      DataField       =   "descricao"
      Height          =   495
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   45
      Top             =   5280
      Width           =   12855
   End
   Begin VB.CommandButton btnCriaODS 
      Height          =   375
      Left            =   7605
      Picture         =   "PedidosLista.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   43
      ToolTipText     =   "Cria ODS"
      Top             =   8400
      Width           =   375
   End
   Begin VB.Timer Timer2 
      Left            =   1080
      Top             =   3240
   End
   Begin VB.Frame Frame1 
      Caption         =   "Filtros"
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
      Left            =   113
      TabIndex        =   14
      Top             =   5880
      Width           =   12855
      Begin VB.Frame Frame4 
         Caption         =   "Contém a palavra ou texto na Descrição do Serviço Solicitado(Digite e clique em atualizar)"
         Height          =   615
         Left            =   120
         TabIndex        =   48
         Top             =   1680
         Width           =   7935
         Begin VB.TextBox txtPesquisa 
            Height          =   315
            Left            =   120
            TabIndex        =   49
            Top             =   240
            Width           =   7695
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Data de abertura"
         Height          =   855
         Left            =   6060
         TabIndex        =   28
         Top             =   240
         Width           =   2505
         Begin VB.OptionButton optTodasAbertura 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   30
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optPorPeriodoAbertura 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1080
            TabIndex        =   29
            Top             =   170
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtpFimAbertura 
            Height          =   255
            Left            =   1260
            TabIndex        =   31
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   114360321
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioAbertura 
            Height          =   255
            Left            =   45
            TabIndex        =   32
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   114360323
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "Data de conclusão"
         Height          =   855
         Left            =   8565
         TabIndex        =   19
         Top             =   240
         Width           =   2505
         Begin VB.OptionButton optProPeriodoConclusao 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1110
            TabIndex        =   21
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasConclusao 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   20
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFimConclusao 
            Height          =   255
            Left            =   1260
            TabIndex        =   22
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   114360321
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioConclusao 
            Height          =   255
            Left            =   45
            TabIndex        =   23
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   114360323
            CurrentDate     =   39736
         End
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Caption         =   "Atualizar"
         Height          =   375
         Left            =   11160
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   150
         UseMaskColor    =   -1  'True
         Width           =   1575
      End
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   375
         Left            =   11160
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   555
         UseMaskColor    =   -1  'True
         Width           =   1575
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "Visualizar impressão"
         Height          =   495
         Left            =   11160
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   37
         Top             =   960
         UseMaskColor    =   -1  'True
         Width           =   1575
      End
      Begin VB.Frame Frame3 
         Caption         =   "Titular"
         Height          =   615
         Left            =   2760
         TabIndex        =   35
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboResponsavel 
            Height          =   315
            ItemData        =   "PedidosLista.frx":0C18
            Left            =   120
            List            =   "PedidosLista.frx":0C1A
            Sorted          =   -1  'True
            TabIndex        =   36
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Classificação"
         Height          =   615
         Left            =   4125
         TabIndex        =   33
         Top             =   240
         Width           =   1935
         Begin VB.ComboBox cboClassificacao 
            Height          =   315
            ItemData        =   "PedidosLista.frx":0C1C
            Left            =   120
            List            =   "PedidosLista.frx":0C1E
            Sorted          =   -1  'True
            TabIndex        =   34
            Text            =   "Todos"
            Top             =   240
            Width           =   1695
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Estrutura"
         Height          =   615
         Left            =   120
         TabIndex        =   26
         Top             =   240
         Width           =   1575
         Begin VB.CommandButton btnMaisEstrutura 
            Caption         =   "+"
            Height          =   315
            Left            =   1200
            TabIndex        =   47
            Top             =   240
            Width           =   255
         End
         Begin VB.ComboBox cboEstrutura 
            Height          =   315
            ItemData        =   "PedidosLista.frx":0C20
            Left            =   120
            List            =   "PedidosLista.frx":0C22
            Sorted          =   -1  'True
            TabIndex        =   27
            Text            =   "Todos"
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Unidade"
         Height          =   615
         Left            =   1695
         TabIndex        =   24
         Top             =   240
         Width           =   1095
         Begin VB.ComboBox cboUnidade 
            Height          =   315
            ItemData        =   "PedidosLista.frx":0C24
            Left            =   120
            List            =   "PedidosLista.frx":0C26
            Sorted          =   -1  'True
            TabIndex        =   25
            Text            =   "Todos"
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Situação"
         Height          =   495
         Left            =   120
         TabIndex        =   15
         Top             =   1080
         Width           =   9375
         Begin VB.OptionButton optRecusados 
            Caption         =   "Recusados"
            Height          =   195
            Left            =   8040
            TabIndex        =   44
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optMais30dias 
            Caption         =   "Pendentes a + de 30 dias"
            Height          =   195
            Left            =   5760
            TabIndex        =   41
            Top             =   240
            Width           =   2175
         End
         Begin VB.OptionButton optPedidosSemOds 
            Caption         =   "Pedidos sem ODS"
            Height          =   195
            Left            =   3840
            TabIndex        =   40
            Top             =   240
            Width           =   1695
         End
         Begin VB.OptionButton optPendentes 
            Caption         =   "Pendentes"
            Height          =   195
            Left            =   1245
            TabIndex        =   18
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton optConcluidas 
            Caption         =   "Concluídas"
            Height          =   195
            Left            =   2580
            TabIndex        =   17
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optSituacaoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   150
            TabIndex        =   16
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.CheckBox chkSemTratamento 
         Caption         =   "Sem Tratamento"
         Height          =   375
         Left            =   9720
         TabIndex        =   42
         Top             =   1200
         Width           =   1335
      End
   End
   Begin VB.CommandButton btnExcluir 
      Height          =   375
      Left            =   10275
      Picture         =   "PedidosLista.frx":0C28
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Excluir pedido"
      Top             =   8400
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   4613
      TabIndex        =   0
      Text            =   "1"
      Top             =   8490
      Width           =   735
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   7223
      Picture         =   "PedidosLista.frx":0D9A
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Último pedido"
      Top             =   8400
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   6848
      Picture         =   "PedidosLista.frx":0E9C
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Avança"
      Top             =   8400
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   6473
      Picture         =   "PedidosLista.frx":100E
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Volta"
      Top             =   8400
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   6098
      Picture         =   "PedidosLista.frx":1180
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Primeiro pedido"
      Top             =   8400
      Width           =   375
   End
   Begin VB.CommandButton btnNovoReg 
      Height          =   375
      Left            =   9525
      Picture         =   "PedidosLista.frx":1282
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Incluir pedido"
      Top             =   8400
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   7980
      Picture         =   "PedidosLista.frx":1384
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Sair"
      Top             =   8400
      Width           =   375
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   375
      Left            =   9900
      Picture         =   "PedidosLista.frx":1486
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Altera pedido"
      Top             =   8400
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   375
      Left            =   5723
      Picture         =   "PedidosLista.frx":1588
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Visualizar pedido"
      Top             =   8400
      Width           =   375
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   5348
      Picture         =   "PedidosLista.frx":16FA
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Pesquisa pedido"
      Top             =   8400
      Width           =   375
   End
   Begin MSDataGridLib.DataGrid dtgPedidos 
      Height          =   4815
      Left            =   120
      TabIndex        =   11
      Top             =   120
      Width           =   12855
      _ExtentX        =   22675
      _ExtentY        =   8493
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   13
      BeginProperty Column00 
         DataField       =   "PEDIDO"
         Caption         =   "PEDIDO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "EMISSAO"
         Caption         =   "EMISSÃO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "AREAACIONADA"
         Caption         =   "AREA"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "ODS_GERADA"
         Caption         =   "ODS"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column04 
         DataField       =   "ESTRUTURA"
         Caption         =   "ESTRUTURA"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column05 
         DataField       =   "UNIDADE"
         Caption         =   "UN."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "EQUIPAMENTO"
         Caption         =   "EQUIPAMENTO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "DESCRICAO"
         Caption         =   "DESCRICÃO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   "LIBERADO"
         Caption         =   "LIBERADO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "Sim"
            FalseValue      =   "Não"
            NullValue       =   ""
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   "INFORMACAO"
         Caption         =   "FEITO POR"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column10 
         DataField       =   "DATAPI"
         Caption         =   "PREV.INICIO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   "DATAPT"
         Caption         =   "PREV.TERMINO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column12 
         DataField       =   "DATARR"
         Caption         =   "CONCLUSÃO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   599,811
         EndProperty
         BeginProperty Column04 
            Object.Visible         =   -1  'True
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   404,787
         EndProperty
         BeginProperty Column06 
            Object.Visible         =   -1  'True
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   4004,788
         EndProperty
         BeginProperty Column08 
            Object.Visible         =   0   'False
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column09 
            Object.Visible         =   -1  'True
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column10 
            Object.Visible         =   0   'False
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column11 
            Object.Visible         =   0   'False
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   1005,165
         EndProperty
      EndProperty
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Descrição detalhada do pedido selecionado:"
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
      TabIndex        =   46
      Top             =   5040
      Width           =   3810
   End
   Begin VB.Label lblDepPedido 
      Caption         =   "Pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3870
      TabIndex        =   12
      Top             =   8520
      Width           =   660
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Label1"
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
      Left            =   9600
      TabIndex        =   10
      Top             =   5040
      Width           =   825
   End
End
Attribute VB_Name = "frmPedidosLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim booLimpar As Boolean
Dim strTitulo As String
Private Sub btnAlterar_Click()
On Error GoTo Errado

    frmPedidosAlterar.Show vbModal

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub btnCriaODS_Click()
On Error GoTo Err_Sub
    If rstPedidos!liberado.Value = 0 Then
        MsgBox "Este pedido não está liberado p/ ser criada ODS"
        Exit Sub
    End If
    
    If rstPedidos!recusado.Value <> 0 Then
        MsgBox "Este pedido foi recusado pela manutenção."
        Exit Sub
    End If
    
    If IsNull(rstPedidos!ods_gerada.Value) Then
        If VerComando(Me.Name & ".CriarODS", "I", True) Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            
            If MsgBox("Você deseja realmente criar uma ODS com base no PEDIDO n° " & rstPedidos!pedido & " ?", vbOKCancel, "Atenção!") = vbCancel Then
                Screen.MousePointer = vbDefault 'vbDefault vbHourglass
                Exit Sub
            End If
            
            'Grava os dados do cabeçalho da ODS
            With rstPedidos
                frmOdsVisual.Adodc1.Recordset.Fields("PEDN") = !pedido
                
'                frmOdsVisual.Adodc1.Recordset.Fields("PIC") = !datapi.Value
'                frmOdsVisual.Adodc1.Recordset.Fields("PFECH").Value = !DATAPT.Value
                
                If !Situacao.Value = "" Then
                    frmOdsVisual.Adodc1.Recordset.Fields("DESC1").Value = !DESCRICAO.Value
                Else
                    frmOdsVisual.Adodc1.Recordset.Fields("DESC1").Value = !DESCRICAO.Value & vbCrLf & "OBSERVAÇÕES:- " & !Situacao.Value
                End If
                
                frmOdsVisual.Adodc1.Recordset.Fields("MANUTENÇÃO").Value = !Classificacao.Value
                frmOdsVisual.Adodc1.Recordset.Fields("CLIENTE").Value = "EMAE"
                frmOdsVisual.Adodc1.Recordset.Fields("ARQUIVO").Value = !areaacionada.Value
                frmOdsVisual.Adodc1.Recordset.Fields("PEDS").Value = !DEPTOSOLICITANTE.Value
                frmOdsVisual.Adodc1.Recordset.Fields("INFORMAÇÃO").Value = !informacao.Value
                frmOdsVisual.Adodc1.Recordset.Fields("TELE").Value = !telefone.Value
                frmOdsVisual.Adodc1.Recordset.Fields("RAMAL").Value = !ramal.Value
                frmOdsVisual.Adodc1.Recordset.Fields("PRIORIDADE").Value = !Prioridade.Value
                frmOdsVisual.Adodc1.Recordset.Fields("USINA").Value = !estrutura.Value
                frmOdsVisual.Adodc1.Recordset.Fields("UNIDADE").Value = !unidade.Value
                frmOdsVisual.Adodc1.Recordset.Fields("COD_EQUIP").Value = !COD_EQUIPA.Value
                frmOdsVisual.Adodc1.Recordset.Fields("EQUIPAMENTO").Value = !equipamento.Value
                'frmOdsVisual.Adodc1.Recordset.Fields("INDISPONIVEL").Value = !DISPONIVEL.Value
            End With
            Screen.MousePointer = vbDefault 'vbDefault vbHourglass
            frmOdsVisual.Show vbModal, Me
        End If
    Else
        MsgBox "Desculpe-me, mas esse pedido já foi convertido em ODS"
    End If
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    
Exit_Sub:
    Exit Sub

Err_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    MsgBox Err.Description
    Resume Exit_Sub

End Sub

Private Sub btnexcluir_Click()
On Error GoTo Errado

        If Not IsNull(rstPedidos!ods_gerada) Then
            MsgBox "Este pedido não pode ser cancelado, ele já gerou ODS. Para cancelar entre em contato com LM.", , "SGCS"
            Exit Sub
        End If
        
        frmExclusaoPedido.Label2 = rstPedidos!pedido
        frmExclusaoPedido.Label3 = Date
        frmExclusaoPedido.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnImprimir_Click()
On Error GoTo Errado
'Atribui o recordset ao Datasource do relatório

    rsRelat.Source = rstPedidos.Source
    
    If Not rstPedidos.EOF Then
        rsRelat.Open , cnn, adOpenStatic, adLockReadOnly
            Set rptRelatorioPsv.DataSource = rsRelat
        
            rptRelatorioPsv.Sections("section2").Controls("lbltitulo").Caption = strTitulo
            rptRelatorioPsv.Show vbModal
        rsRelat.Close
        Else
        MsgBox "Não existem dados a serem impressos", vbInformation, "Alerta"
    End If


Exit_SemErro:
    Exit Sub

Errado:
    
    MsgBox Err.Description
    
    Resume Exit_SemErro

End Sub

Private Sub btnLimparFiltros_Click()
On Error GoTo Errado
Dim rsCombo As New ADODB.Recordset

booLimpar = True
    
    Screen.MousePointer = vbHourglass
    
    cboResponsavel.Text = "Todos"
    cboClassificacao = "Todos"
    cboEstrutura = "Todos"
    dtpInicioAbertura.Value = Date - 30
    dtpFimAbertura.Value = Date
    dtpInicioConclusao.Value = Date - 30
    dtpFimConclusao.Value = Date
    optSituacaoTodas.Value = True
    optTodasConclusao.Value = True
    optTodasAbertura.Value = True
    chkAguardandoLiberacao = False
    strTitulo = ""

    'preenche combo unidade
            With rsCombo
            rsCombo.Open "select distinct unidade as unidade from pedidoslt where deptosolicitante='" & cDepPedido & "' order by unidade", cnn, adOpenStatic, adLockReadOnly
            cboUnidade.Clear
            Do While Not .EOF
                If Not IsNull(!unidade) Then
                    cboUnidade.AddItem !unidade
                End If
                .MoveNext
            Loop
            .Close
            cboUnidade.AddItem "Todos"
            End With

    cboUnidade = "Todos"
    
    If rstPedidos.State = adStateOpen Then rstPedidos.Close
    
    If IsLoaded("frmOdsLista") Then
        rstPedidos.Open "Select * from pedidoslt where liberado <>0 order by emissao", cnn, adOpenKeyset, adLockOptimistic
    Else
        rstPedidos.Open "Select * from pedidoslt where deptosolicitante ='" & cDepPedido & "' and liberado <>0 order by pedido", cnn, adOpenKeyset, adLockOptimistic
    End If
    
    Set dtgPedidos.DataSource = rstPedidos
    rstPedidos.MoveLast
    Set Text1.DataSource = rstPedidos
    Me.Caption = "Lista de pedidos"
    
    If IsLoaded("frmOdsLista") Then optPedidosSemOds.Value = True

    Label1.Caption = "Total de " & rstPedidos.RecordCount & " pedidos"
    
    btnAplicarFiltro.BackColor = vbButtonFace
    
    booLimpar = False
    
    Screen.MousePointer = vbDefault

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnMaisEstrutura_Click()

    frmMaisEstrutura.Show vbModal, Me

End Sub

Private Sub btnNovoReg_Click()
On Error GoTo Errado
  
    frmPedidosIncluir.Show vbModal

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnProcurarTudo_Click()
On Error GoTo Errado

    cTabela = "Pedidoslt"
    Set oObjeto = rstPedidos
    
    frmFiltro.Show vbModal, Me

   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVisualizar_Click()
On Error GoTo Errado

    frmPedidosVisual.Show vbModal
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub chkAguardandoLiberacao_Click()

        btnAplicarFiltro_Click

End Sub

Private Sub Command1_Click()

End Sub

Private Sub chkSemTratamento_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub dtgPedidos_DblClick()
On Error GoTo Errado

    btnVisualizar_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgPedidos_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Errado

     edProcura.Text = dtgPedidos.Columns(0)
     
Exit_SemErro:
    Exit Sub
Errado:
    If Err.Number = 6160 Or Err.Number = 7009 Then
        Resume Next
    Else
        MsgBox Err.Description
    End If
    
    Resume Exit_SemErro
    
End Sub

Private Sub dtpInicioAbertura_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub edProcura_KeyPress(KeyAscii As Integer)
On Error GoTo Errado

    Select Case KeyAscii
        Case vbKeyReturn
            btnLocalizar_Click
    End Select

   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If Not IsNumeric(edProcura) Then
        MsgBox "Voce digitou ''" & edProcura & "''. Não é um numero válido.", vbCritical, "Alerta"
        edProcura.BackColor = vbYellow
        Exit Sub
    End If
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Pedido p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
       
        rstPedidos.Find ("Pedido ='" & cPesq & "'"), , , 1
        
        If rstPedidos.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Pedido " & edProcura.Text
            rstPedidos.MoveFirst
        End If
    End If
    
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub btnSair_Click()
On Error GoTo Errado

    Unload Me
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    rstPedidos.MovePrevious

    If rstPedidos.BOF Then
        rstPedidos.MoveFirst
        btnPrimeiroReg.Enabled = False
        btnVoltaReg.Enabled = False
    End If
    
    btnAvancaReg.Enabled = True
    btnUltimoReg.Enabled = True
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Errado
    rstPedidos.MoveNext

    If rstPedidos.EOF Then
        rstPedidos.MoveLast
        btnUltimoReg.Enabled = False
        btnAvancaReg.Enabled = False
    End If
    
    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True
 
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstPedidos.MoveLast
        
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True
    btnUltimoReg.Enabled = False
    
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstPedidos.MoveFirst
    
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
    btnUltimoReg.Enabled = True
    btnPrimeiroReg.Enabled = False
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim rsCombo As New ADODB.Recordset

    Label1.Caption = "Total de " & rstPedidos.RecordCount & " pedido(s)"
    
     'Preeche combo classificação
    With rsCombo
    If IsLoaded("frmOdsLista") Then
        rsCombo.Open "select distinct classificacao as classificacao from pedidoslt where liberado <>0 order by classificacao", cnn, adOpenStatic, adLockReadOnly
    Else
        rsCombo.Open "select distinct classificacao as classificacao from pedidoslt where deptosolicitante='" & cDepPedido & "' and liberado <>0 order by classificacao", cnn, adOpenStatic, adLockReadOnly
    End If
    
    'cboCliente.Clear
    Do While Not .EOF
        If Not IsNull(!Classificacao) Then
            cboClassificacao.AddItem !Classificacao
        End If
        .MoveNext
    Loop
    .Close
    cboClassificacao.AddItem "Todos"
    End With
    
     'Preeche combo estrutura
    With rsCombo
    
    If IsLoaded("frmOdsLista") Then
        rsCombo.Open "select distinct estrutura as usina from pedidoslt where liberado <>0 order by usina", cnn, adOpenStatic, adLockReadOnly
    Else
        rsCombo.Open "select distinct estrutura as usina from pedidoslt where deptosolicitante='" & cDepPedido & "' and liberado <>0 order by usina", cnn, adOpenStatic, adLockReadOnly
    End If
    
    'cboCliente.Clear
    Do While Not .EOF
        If Not IsNull(!usina) Then
            cboEstrutura.AddItem !usina
        End If
        .MoveNext
    Loop
    .Close
    cboEstrutura.AddItem "Todos"
    End With
    
     'Preeche combo unidade
    With rsCombo
    
    If IsLoaded("frmOdsLista") Then
        rsCombo.Open "select distinct unidade as unidade from pedidoslt where LIBERADO <> 0 order by unidade", cnn, adOpenStatic, adLockReadOnly
    Else
        rsCombo.Open "select distinct unidade as unidade from pedidoslt where deptosolicitante='" & cDepPedido & "' and liberado <>0 order by unidade", cnn, adOpenStatic, adLockReadOnly
    End If
    
    Do While Not .EOF
        If Not IsNull(!unidade) Then
            cboUnidade.AddItem !unidade
        End If
        .MoveNext
    Loop
    .Close
    cboUnidade.AddItem "Todos"
    End With
    
     'Preeche combo responsavel
    With rsCombo
    
    If IsLoaded("frmOdsLista") Then
        rsCombo.Open "select distinct areaacionada from pedidoslt where liberado <>0 order by areaacionada", cnn, adOpenStatic, adLockReadOnly
    Else
        rsCombo.Open "select distinct areaacionada from pedidoslt where deptosolicitante='" & cDepPedido & "' and liberado <>0 order by areaacionada", cnn, adOpenStatic, adLockReadOnly
    End If
    
    Do While Not .EOF
        If Not IsNull(!areaacionada) Then
            cboResponsavel.AddItem !areaacionada
        End If
        .MoveNext
    Loop
    .Close
    cboResponsavel.AddItem "Todos"
    End With
    
    Frame8.Height = 495
    dtpInicioAbertura.Value = Date - 30
    dtpFimAbertura.Value = Date
    
    Frame11.Height = 495
    dtpInicioConclusao.Value = Date - 30
    dtpFimConclusao.Value = Date

                
    Set dtgPedidos.DataSource = rstPedidos
    Set Text1.DataSource = rstPedidos
    edProcura.Text = dtgPedidos.Columns(0)
    
    btnExcluir.Enabled = (nNivelUsuario >= 5)
    btnCriaODS.Enabled = cPlanejamento
    
    booLimpar = False
    strTitulo = ""
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
Private Sub btnAplicarFiltro_Click()
On Error GoTo Errado
    Dim strFiltro As String
    Dim strData As String
    Dim strDataInicio As String
    Dim strDataFim As String
    Dim strDataInicioAbertura As String
    Dim strDataFimAbertura As String
    Dim strDataInicioConclusao As String
    Dim strDataFimConclusao As String
    Dim strDatamenos30 As String
    
    Timer2.Interval = 0
    Me.Caption = "Lista de Pedidos"
    strTitulo = ""
    
'    If IsLoaded("frmOdsLista") Then
'        strFiltro = "select * from pedidoslt where liberado <> 0"
'    Else
    strFiltro = "select * from pedidoslt where deptosolicitante ='" & cDepPedido & "' and liberado <> 0"
'    End If
    
    If cboEstrutura <> "Todos" Then
       strFiltro = strFiltro & " and estrutura='" & cboEstrutura & "'"
       strTitulo = strTitulo & "/Estrutura " & cboEstrutura
    End If

    If cboUnidade <> "Todos" Then
       strFiltro = strFiltro & " and unidade='" & cboUnidade & "'"
       strTitulo = strTitulo & "/Unidade " & cboUnidade
    End If
    
    If optPendentes.Value Then
        strFiltro = strFiltro & " and DATARR is null and recusado=0"
        strTitulo = strTitulo & "/Pendentes"
    End If
    
    If optConcluidas.Value Then
        strFiltro = strFiltro & " and datarr is not null and recusado=0"
        strTitulo = strTitulo & "/Concluidas"
    End If
    
    If cboResponsavel <> "Todos" Then
        strFiltro = strFiltro & " and areaacionada='" & cboResponsavel & "'"
        strTitulo = strTitulo & "/Responsável " & cboResponsavel
    End If

    If cboClassificacao <> "Todos" Then
       strFiltro = strFiltro & " and classificacao='" & cboClassificacao & "'"
       strTitulo = strTitulo & "/Classificação " & cboClassificacao
    End If
    
    If optPedidosSemOds.Value Then
        strFiltro = strFiltro & " and ods_gerada is null and (recusado <> 1 OR recusado is null)"
        strTitulo = strTitulo & "/Sem ODS"
    End If
    
    If optRecusados.Value Then
        strFiltro = strFiltro & " and recusado=1"
        strTitulo = strTitulo & "/Recusados"
    End If


    '**************************************************************
    'Tratar datas
        strDatamenos30 = Date - 30
        strDatamenos30 = Month(strDatamenos30) & "/" & Day(strDatamenos30) & "/" & Year(strDatamenos30)
        strData = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
        strDataInicioAbertura = Month(Me.dtpInicioAbertura) & "/" & Day(Me.dtpInicioAbertura) & "/" & Year(Me.dtpInicioAbertura)
        strDataFimAbertura = Month(Me.dtpFimAbertura) & "/" & Day(Me.dtpFimAbertura) & "/" & Year(Me.dtpFimAbertura)
        strDataInicioConclusao = Month(Me.dtpInicioConclusao) & "/" & Day(Me.dtpInicioConclusao) & "/" & Year(Me.dtpInicioConclusao)
        strDataFimConclusao = Month(Me.dtpFimConclusao) & "/" & Day(Me.dtpFimConclusao) & "/" & Year(Me.dtpFimConclusao)
    '***********************************************************
    If optMais30dias.Value Then
        strFiltro = strFiltro & " and emissao <'" & strDatamenos30 & "' and DATARR IS NULL and recusado=0"
        strTitulo = strTitulo & "/Pendentes a mais de 30 dias"
    End If
    
    If optPorPeriodoAbertura.Value Then
        strFiltro = strFiltro & " and EMISSAO >='" & strDataInicioAbertura & "' AND EMISSAO <='" & strDataFimAbertura & "'"
        strTitulo = strTitulo & "/Por periodo de Abertura de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If

    If optProPeriodoConclusao.Value Then
        strFiltro = strFiltro & " and DATARR >='" & strDataInicioConclusao & "' AND DATARR <='" & strDataFimConclusao & "'"
        strTitulo = strTitulo & "/Por periodo de conclusão de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If

    If chkSemTratamento Then
        strFiltro = strFiltro & " and ((Tratamento is null and ods_gerada is null) and (recusado <> 1 OR recusado is null))"
        strTitulo = strTitulo & "/Sem tratamento"
    End If
    
    If txtPesquisa <> "" Then
        strFiltro = strFiltro & " and DESCRICAO like '%" & txtPesquisa & "%'"
        strTitulo = strTitulo & "/Contém " & txtPesquisa & " na Descrição"
    End If
    
    If IsLoaded("frmOdsLista") Then
        strFiltro = strFiltro & " order by emissao"
    Else
        strFiltro = strFiltro & " order by pedido"
    End If
    
    If rstPedidos.State = adStateOpen Then rstPedidos.Close
    
    rstPedidos.Open strFiltro, cnn, adOpenKeyset, adLockOptimistic
    Set dtgPedidos.DataSource = rstPedidos
    Set Text1.DataSource = rstPedidos
    Label1.Caption = "Total de " & rstPedidos.RecordCount & " pedidos"
    
    If Not rstPedidos.EOF Or Not rstPedidos.BOF Then
        rstPedidos.MoveLast
        Me.Caption = Me.Caption & "/" & strTitulo
    Else
        MsgBox "Não exitem Pedidos com este filtro."
        'btnLimparFiltros_Click
    End If

    btnAplicarFiltro.BackColor = vbButtonFace

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub Form_Unload(Cancel As Integer)

    If rstPedidos.State = adStateOpen Then rstPedidos.Close

End Sub


Private Sub optConcluidas_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optMais30dias_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optPedidosSemOds_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optPendentes_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optPorPeriodoAbertura_Click()
On Error GoTo Errado

    Timer2.Interval = 500
    'dimensiona frame quando seleciona por periodo
    If optPorPeriodoAbertura.Value = True Then
        Frame8.Height = 855
        Else
        Frame8.Height = 495
    End If
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub

Private Sub optProPeriodoConclusao_Click()
On Error GoTo Errado

    Timer2.Interval = 500
    'dimensiona frame quando seleciona por periodo
    If optProPeriodoConclusao.Value = True Then
        Frame11.Height = 855
        Else
        Frame11.Height = 495
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub

Private Sub optRecusados_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optSituacaoTodas_Click()

    If Not booLimpar Then btnAplicarFiltro_Click

End Sub


Private Sub optTodasAbertura_Click()
On Error GoTo Errado

    If Frame8.Height = 855 Then
        Frame8.Height = 495
    End If
    
    Timer2.Interval = 0

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optTodasConclusao_Click()
On Error GoTo Errado

    If Frame11.Height = 855 Then
        Frame11.Height = 495
    End If
    Timer2.Interval = 0

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub


Private Sub cboClassificacao_Change()
On Error GoTo Errado

    If cboClassificacao <> "Todos" Then Timer2.Interval = 500

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboClassificacao_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboCliente_Change()
On Error GoTo Errado

    If cboCliente <> "Todos" Then Timer2.Interval = 500

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub cboCliente_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboEstrutura_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboEstrutura_Validate(Cancel As Boolean)
On Error GoTo Errado
Dim rsCombo As New ADODB.Recordset

     'Preeche combo unidade
        If cboEstrutura <> "Todos" Then
            With rsCombo
            rsCombo.Open "select distinct unidade as unidade from pedidoslt where estrutura='" & cboEstrutura & "' and deptosolicitante ='" & cDepPedido & "' order by unidade", cnn, adOpenStatic, adLockReadOnly
            cboUnidade.Clear
            Do While Not .EOF
                If Not IsNull(!unidade) Then
                    cboUnidade.AddItem !unidade
                End If
                .MoveNext
            Loop
            .Close
            cboUnidade.AddItem "Todos"
            End With
            cboUnidade = "Todos"
        Else
            With rsCombo
            rsCombo.Open "select distinct unidade as unidade from pedidoslt where deptosolicitante ='" & cDepPedido & "' order by unidade", cnn, adOpenStatic, adLockReadOnly
            cboUnidade.Clear
            Do While Not .EOF
                If Not IsNull(!unidade) Then
                    cboUnidade.AddItem !unidade
                End If
                .MoveNext
            Loop
            .Close
            cboUnidade.AddItem "Todos"
            End With
            cboUnidade = "Todos"

        End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    

End Sub


Private Sub cboResponsavel_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboUnidade_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub Timer2_Timer()
On Error GoTo Errado

    If btnAplicarFiltro.BackColor <> vbYellow Then
        btnAplicarFiltro.BackColor = vbYellow
    Else
        btnAplicarFiltro.BackColor = vbButtonFace
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
