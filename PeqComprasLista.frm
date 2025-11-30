VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmPeqComprasLista 
   AutoRedraw      =   -1  'True
   Caption         =   "Encaminhamento de Pequenas Compras"
   ClientHeight    =   7725
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12510
   Icon            =   "PeqComprasLista.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7725
   ScaleWidth      =   12510
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnCompararPreços 
      Caption         =   "Comparar preços"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   6480
      TabIndex        =   26
      Top             =   6840
      Width           =   1575
   End
   Begin VB.CommandButton btnPesquisaDescricao 
      Caption         =   "Pesquisar lista de materiais"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4860
      TabIndex        =   25
      Top             =   6840
      Width           =   1575
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   495
      Left            =   10367
      Picture         =   "PeqComprasLista.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   24
      ToolTipText     =   "Último registro"
      Top             =   6855
      Width           =   495
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   495
      Left            =   9864
      Picture         =   "PeqComprasLista.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Avança um registro"
      Top             =   6855
      Width           =   495
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   495
      Left            =   9361
      Picture         =   "PeqComprasLista.frx":0B3E
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Volta um registro"
      Top             =   6855
      Width           =   495
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   495
      Left            =   8858
      Picture         =   "PeqComprasLista.frx":0CB0
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Primeiro registro"
      Top             =   6855
      Width           =   495
   End
   Begin VB.CommandButton btnNovoReg 
      Enabled         =   0   'False
      Height          =   495
      Left            =   10870
      Picture         =   "PeqComprasLista.frx":0DB2
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Novo registro"
      Top             =   6855
      Width           =   495
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   11880
      Picture         =   "PeqComprasLista.frx":0EB4
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Sai"
      Top             =   6855
      Width           =   495
   End
   Begin VB.CommandButton btnAlterar 
      Enabled         =   0   'False
      Height          =   495
      Left            =   11373
      Picture         =   "PeqComprasLista.frx":0FB6
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Altera registro"
      Top             =   6855
      Width           =   495
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   495
      Left            =   8355
      Picture         =   "PeqComprasLista.frx":10B8
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Visualiza"
      Top             =   6855
      Width           =   495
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
      Height          =   1695
      Left            =   120
      TabIndex        =   6
      Top             =   4920
      Width           =   12255
      Begin VB.Frame Frame6 
         Caption         =   "Ano"
         Height          =   615
         Left            =   1695
         TabIndex        =   29
         Top             =   960
         Width           =   1455
         Begin VB.ComboBox cboAno 
            Height          =   315
            ItemData        =   "PeqComprasLista.frx":122A
            Left            =   120
            List            =   "PeqComprasLista.frx":1240
            Sorted          =   -1  'True
            TabIndex        =   30
            Text            =   "Todos"
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Mês"
         Height          =   615
         Left            =   240
         TabIndex        =   27
         Top             =   960
         Width           =   1455
         Begin VB.ComboBox cboMes 
            Height          =   315
            ItemData        =   "PeqComprasLista.frx":1269
            Left            =   120
            List            =   "PeqComprasLista.frx":1294
            Sorted          =   -1  'True
            TabIndex        =   28
            Text            =   "Todos"
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Comprador"
         Height          =   615
         Left            =   1695
         TabIndex        =   15
         Top             =   240
         Width           =   3975
         Begin VB.ComboBox cboComprador 
            Height          =   315
            ItemData        =   "PeqComprasLista.frx":12C6
            Left            =   120
            List            =   "PeqComprasLista.frx":12C8
            Sorted          =   -1  'True
            TabIndex        =   16
            Text            =   "Todos"
            Top             =   240
            Width           =   3735
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Sigla"
         Height          =   615
         Left            =   240
         TabIndex        =   13
         Top             =   240
         Width           =   1455
         Begin VB.ComboBox cboSigla 
            Height          =   315
            ItemData        =   "PeqComprasLista.frx":12CA
            Left            =   120
            List            =   "PeqComprasLista.frx":12CC
            Sorted          =   -1  'True
            TabIndex        =   14
            Text            =   "Todos"
            Top             =   240
            Width           =   1215
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Fornecedor"
         Height          =   615
         Left            =   5670
         TabIndex        =   11
         Top             =   240
         Width           =   3735
         Begin VB.ComboBox cboFornecedor 
            Height          =   315
            ItemData        =   "PeqComprasLista.frx":12CE
            Left            =   120
            List            =   "PeqComprasLista.frx":12D0
            TabIndex        =   12
            Text            =   "Todos"
            Top             =   240
            Width           =   3495
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Numero"
         Height          =   615
         Left            =   9405
         TabIndex        =   9
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboNumero 
            Height          =   315
            ItemData        =   "PeqComprasLista.frx":12D2
            Left            =   120
            List            =   "PeqComprasLista.frx":12D4
            TabIndex        =   10
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.CommandButton btnAplicarFiltros 
         Caption         =   "Aplicar filtros"
         Height          =   375
         Left            =   10920
         TabIndex        =   8
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   375
         Left            =   10920
         TabIndex        =   7
         Top             =   600
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnPesqEmpresa 
      Caption         =   "Pesquisar Cadastro de Fonecedores"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1620
      TabIndex        =   5
      Top             =   6840
      Width           =   1815
   End
   Begin VB.CommandButton btnCadin 
      Caption         =   "Consultar CADIN"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   120
      TabIndex        =   4
      Top             =   6855
      Width           =   1455
   End
   Begin VB.CommandButton btnCadastraFornecedor 
      Caption         =   "Cadastrar Fornecedor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3480
      TabIndex        =   3
      Top             =   6840
      Width           =   1335
   End
   Begin VB.TextBox txtContar 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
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
      Left            =   11400
      TabIndex        =   0
      Top             =   4590
      Width           =   615
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "PeqComprasLista.frx":12D6
      Height          =   4455
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   12240
      _ExtentX        =   21590
      _ExtentY        =   7858
      _Version        =   393216
      AllowUpdate     =   0   'False
      Enabled         =   -1  'True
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
      ColumnCount     =   19
      BeginProperty Column00 
         DataField       =   "IDPeqCompras"
         Caption         =   "Numero"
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
         DataField       =   "Data"
         Caption         =   "Data"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column02 
         DataField       =   "Comprador"
         Caption         =   "Comprador"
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
         DataField       =   "Sigla"
         Caption         =   "Sigla"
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
         DataField       =   "EmpContratadaNome"
         Caption         =   "Empresa Contratada"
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
         DataField       =   "EmpContratadaCNPJ"
         Caption         =   "EmpContratadaCNPJ"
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
         DataField       =   "NumeroNF"
         Caption         =   "Numero N.F."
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
         DataField       =   "ConsultaCadin"
         Caption         =   "ConsultaCadin"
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
         DataField       =   "EmpresaConsultada1Nome"
         Caption         =   "EmpresaConsultada1Nome"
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
      BeginProperty Column09 
         DataField       =   "EmpresaConsultada1Contato"
         Caption         =   "EmpresaConsultada1Contato"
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
         DataField       =   "EmpresaConsultada1Telefone"
         Caption         =   "EmpresaConsultada1Telefone"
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
         DataField       =   "EmpresaConsultada1Valor"
         Caption         =   "EmpresaConsultada1Valor"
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
         DataField       =   "EmpresaConsultada2Nome"
         Caption         =   "EmpresaConsultada2Nome"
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
      BeginProperty Column13 
         DataField       =   "EmpresaConsultada2Contato"
         Caption         =   "EmpresaConsultada2Contato"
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
      BeginProperty Column14 
         DataField       =   "EmpresaConsultada2Telefone"
         Caption         =   "EmpresaConsultada2Telefone"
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
      BeginProperty Column15 
         DataField       =   "EmpresaConsultada2Valor"
         Caption         =   "EmpresaConsultada2Valor"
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
      BeginProperty Column16 
         DataField       =   "Coordenador"
         Caption         =   "Coordenador"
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
      BeginProperty Column17 
         DataField       =   "Gerente"
         Caption         =   "Gerente"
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
      BeginProperty Column18 
         DataField       =   "Conclusão"
         Caption         =   "Conclusão"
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
            Alignment       =   2
            ColumnWidth     =   645,165
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   4004,788
         EndProperty
         BeginProperty Column03 
            Object.Visible         =   -1  'True
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   4004,788
         EndProperty
         BeginProperty Column05 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column06 
            Alignment       =   2
            Object.Visible         =   -1  'True
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column07 
            Object.Visible         =   0   'False
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column08 
            Object.Visible         =   0   'False
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column09 
            Object.Visible         =   0   'False
            ColumnWidth     =   2129,953
         EndProperty
         BeginProperty Column10 
            Object.Visible         =   0   'False
            ColumnWidth     =   2204,788
         EndProperty
         BeginProperty Column11 
            Object.Visible         =   0   'False
            ColumnWidth     =   1934,929
         EndProperty
         BeginProperty Column12 
            Object.Visible         =   0   'False
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column13 
            Object.Visible         =   0   'False
            ColumnWidth     =   2129,953
         EndProperty
         BeginProperty Column14 
            Object.Visible         =   0   'False
            ColumnWidth     =   2204,788
         EndProperty
         BeginProperty Column15 
            Object.Visible         =   0   'False
            ColumnWidth     =   1934,929
         EndProperty
         BeginProperty Column16 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column17 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column18 
            Object.Visible         =   0   'False
            ColumnWidth     =   1005,165
         EndProperty
      EndProperty
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Total de Registros:"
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
      Left            =   9570
      TabIndex        =   2
      Top             =   4590
      Width           =   1635
   End
End
Attribute VB_Name = "frmPeqComprasLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAlterar_Click()
On Error GoTo Errado

    cOperacao = "Editar"
    frmPeqComprasVisual.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCompararPreços_Click()
'Tratamento de erros
On Error GoTo Errado

    strPalavraChave = InputBox("Digite a palavra chave a ser pesquisada.")
    
    frmPeqComprasListaCompara.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLimparFiltros_Click()
On Error GoTo Errado

    cboSigla = "Todos"
    cboFornecedor = "Todos"
    cboComprador = "Todos"
    cboNumero = "Todos"
    
    btnAplicarFiltros_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnNovoReg_Click()
On Error GoTo Errado

    cOperacao = "Incluir"
    frmPeqComprasVisual.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnPesqEmpresa_Click()
On Error GoTo Errado
    
    strTipoLista = "EmpresaContratada"
    frmLista.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnPesquisaDescricao_Click()
On Error GoTo Errado

    strTipoLista = "Materiais"
    frmLista.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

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

Private Sub btnVisualizar_Click()
On Error GoTo Errado

    cOperacao = "Visualizar"
    frmPeqComprasVisual.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboComprador_Click()

    btnAplicarFiltros_Click

End Sub

Private Sub cboComprador_DropDown()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset

    'carrega combos
    With rstCombo
        'comprador
        .Open "select distinct comprador from peqcompras order by comprador", cnn, adOpenStatic, adLockReadOnly
        cboComprador.Clear
        Do While Not .EOF
            cboComprador.AddItem !COMPRADOR
            .MoveNext
        Loop
        cboComprador.AddItem "Todos"
        cboComprador.Text = "Todos"
        .Close
    End With

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboFornecedor_Click()

    btnAplicarFiltros_Click

End Sub

Private Sub cboFornecedor_DropDown()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset

    'carrega combos
    With rstCombo
        'fornecedor
        .Open "select distinct EmpContratadaNome from peqcompras order by EmpContratadaNome", cnn, adOpenStatic, adLockReadOnly
        cboFornecedor.Clear
        Do While Not .EOF
            cboFornecedor.AddItem !EmpContratadaNome
            .MoveNext
        Loop
        cboFornecedor.AddItem "Todos"
        cboFornecedor.Text = "Todos"
        .Close
    End With

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboNumero_Click()

    btnAplicarFiltros_Click

End Sub

Private Sub cboNumero_DropDown()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset
    'carrega combos
    With rstCombo
         'numero
        .Open "select distinct IDPeqCompras from peqcompras order by IDPeqCompras", cnn, adOpenStatic, adLockReadOnly
        cboNumero.Clear
        Do While Not .EOF
            cboNumero.AddItem !IDPeqCompras
            .MoveNext
        Loop
        cboNumero.AddItem "Todos"
        cboNumero.Text = "Todos"
        .Close
    End With
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboSigla_Click()

    btnAplicarFiltros_Click

End Sub

Private Sub cboSigla_DropDown()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset

    'carrega combos
    With rstCombo
        'sigla
        .Open "select distinct sigla from peqcompras order by sigla", cnn, adOpenStatic, adLockReadOnly
        cboSigla.Clear
        Do While Not .EOF
            cboSigla.AddItem !SIGLA
            .MoveNext
        Loop
        cboSigla.AddItem "Todos"
        cboSigla.Text = "Todos"
        .Close
    End With
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub DataGrid1_DblClick()

    btnVisualizar_Click

End Sub

Private Sub Form_Load()
On Error GoTo Errado

'    btnNovoReg.Enabled = Not cUsuarioExterno
'    btnAlterar.Enabled = Not cUsuarioExterno
    
    rstPeqCompras.Source = "select * from peqcompras order by IDPeqCompras"
    rstPeqCompras.Open , cnn, adOpenKeyset, adLockOptimistic
    
    txtContar = rstPeqCompras.RecordCount
    
    Set DataGrid1.DataSource = rstPeqCompras
    
    rstPeqCompras.MoveLast

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    rstPeqCompras.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstPeqCompras.MoveFirst
    btnAvancaReg.Enabled = True
    btnUltimoReg.Enabled = True
    btnVoltaReg.Enabled = False
    btnPrimeiroReg.Enabled = False

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub btnVoltaReg_Click()
On Error GoTo Errado

    If rstPeqCompras.AbsolutePosition <> 1 Then
        rstPeqCompras.MovePrevious
        btnAvancaReg.Enabled = True
        btnUltimoReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
        btnPrimeiroReg.Enabled = False
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Errado

    If rstPeqCompras.AbsolutePosition <> rstPeqCompras.RecordCount Then
        rstPeqCompras.MoveNext
        btnVoltaReg.Enabled = True
        btnPrimeiroReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
        btnUltimoReg.Enabled = False
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstPeqCompras.MoveLast
    btnAvancaReg.Enabled = False
    btnUltimoReg.Enabled = False
    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnAplicarFiltros_Click()
On Error GoTo Errado
    Dim strFiltro As String
    
    strFiltro = "where (idpeqcompras is not null) "
    
    If cboSigla.Text <> "Todos" Then strFiltro = strFiltro & "and sigla='" & cboSigla & "' "
    If cboComprador.Text <> "Todos" Then strFiltro = strFiltro & "and comprador='" & cboComprador & "' "
    If cboFornecedor.Text <> "Todos" Then strFiltro = strFiltro & "and empContratadanome='" & cboFornecedor & "' "
    If cboNumero.Text <> "Todos" Then strFiltro = strFiltro & "and idpeqcompras=" & cboNumero & " "
    If cboMes <> "Todos" Then
        strFiltro = strFiltro & " and (Month(Data)=" & cboMes & ") "
    End If
    
    If cboAno <> "Todos" Then
        strFiltro = strFiltro & "and (Year(Data)=" & cboAno & ") "
    End If
    
    
    strFiltro = strFiltro & "order by idpeqcompras"
    
    If rstPeqCompras.State = adStateOpen Then rstPeqCompras.Close
    
    rstPeqCompras.Source = "select * from peqcompras " & strFiltro
    
    rstPeqCompras.Open , cnn, adOpenKeyset, adLockOptimistic
    
    txtContar = rstPeqCompras.RecordCount
    
    Set DataGrid1.DataSource = rstPeqCompras
    
    rstPeqCompras.MoveLast

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnCadastraFornecedor_Click()
On Error GoTo Errado

Screen.MousePointer = vbHourglass

    CaminhoDestino = "C:\Documents and Settings\" & sUserID & "\Meus documentos\SGCM"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If

On Error GoTo ErroArquivoOrigem
    Call FileCopy(App.Path & "\ModelosCem\CadastroFornecedor.doc", CaminhoDestino & "\CadastroFornecedor.doc")

On Error GoTo Errado
Dim objWord As Object
    Set objWord = CreateObject("word.application")
    objWord.Visible = True
    objWord.Documents.Open CaminhoDestino & "\CadastroFornecedor.doc"

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
        MsgBox Err.Description & " - Erro nº " & Err.Number
        Resume Exit_SemErro
ErroArquivoOrigem:
        MsgBox "Não é possivel executar a tarefa solicitada. Provavelmente a pasta ModelosSGCM" & vbCrLf & _
               "ou um dos seus componentes foi removido ou renomeado idevidamente." & vbCrLf & _
               "Entre em contato com um dos administradores do sistema.", vbCritical, "Erro ao criar o arquivo Excel."
        Resume Exit_SemErro

End Sub

Private Sub btnCadin_Click()
On Error GoTo Errado

    Call ShellExecute(hwnd, "open", "https://www.fazenda.sp.gov.br/cadin_estadual/pages/publ/cadin.aspx", vbNullString, vbNullString, conSwNormal)
 
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub



