VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmContratosListaGerencia 
   Caption         =   "Gerenciar Processos de Compras ou Contratações"
   ClientHeight    =   9135
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   18315
   Icon            =   "ContratosListaGerencia.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   9135
   ScaleWidth      =   18315
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnExportarExcel 
      Caption         =   "Exportar para Excel"
      Height          =   495
      Left            =   7320
      Picture         =   "ContratosListaGerencia.frx":1CCA
      Style           =   1  'Graphical
      TabIndex        =   47
      Top             =   5760
      Width           =   1935
   End
   Begin VB.Timer Timer2 
      Left            =   3934
      Top             =   8400
   End
   Begin VB.TextBox Text1 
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
      Left            =   14014
      TabIndex        =   28
      Text            =   "Text1"
      Top             =   5910
      Width           =   615
   End
   Begin VB.Frame Frame3 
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
      Height          =   1935
      Left            =   3694
      TabIndex        =   18
      Top             =   6240
      Width           =   13935
      Begin VB.Frame Frame8 
         Caption         =   "Depto.Contratante"
         Height          =   615
         Left            =   10680
         TabIndex        =   55
         Top             =   240
         Width           =   1815
         Begin VB.ComboBox cboDeptoContratante 
            Height          =   315
            ItemData        =   "ContratosListaGerencia.frx":210C
            Left            =   120
            List            =   "ContratosListaGerencia.frx":210E
            Sorted          =   -1  'True
            TabIndex        =   56
            Text            =   "Todos"
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Ano Orçamentário"
         Height          =   615
         Left            =   9000
         TabIndex        =   52
         Top             =   240
         Width           =   1575
         Begin VB.ComboBox cboAnoOrcamentario 
            Height          =   315
            ItemData        =   "ContratosListaGerencia.frx":2110
            Left            =   120
            List            =   "ContratosListaGerencia.frx":2112
            Sorted          =   -1  'True
            TabIndex        =   53
            Text            =   "Todos"
            Top             =   240
            Width           =   1335
         End
      End
      Begin VB.Frame Frame12 
         Caption         =   "Tipo"
         Height          =   615
         Left            =   5460
         TabIndex        =   45
         Top             =   240
         Width           =   1695
         Begin VB.ComboBox cboTipo 
            Height          =   315
            ItemData        =   "ContratosListaGerencia.frx":2114
            Left            =   120
            List            =   "ContratosListaGerencia.frx":2121
            Sorted          =   -1  'True
            TabIndex        =   46
            Text            =   "Todos"
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Situação"
         Height          =   855
         Left            =   120
         TabIndex        =   36
         Top             =   960
         Width           =   12495
         Begin VB.OptionButton optConcluidas 
            Caption         =   "Concluídas"
            Height          =   195
            Left            =   10800
            TabIndex        =   57
            Top             =   600
            Width           =   1215
         End
         Begin VB.OptionButton optEmissaoDoc 
            Caption         =   "Emissão Documentação"
            Height          =   195
            Left            =   1200
            TabIndex        =   54
            Top             =   240
            Width           =   2055
         End
         Begin VB.OptionButton optEmAndamento 
            Caption         =   "Em andamento"
            Height          =   195
            Left            =   9000
            TabIndex        =   51
            Top             =   600
            Width           =   1575
         End
         Begin VB.OptionButton optEnvioDiretoria 
            Caption         =   "Envio para Diretoria"
            Height          =   195
            Left            =   9000
            TabIndex        =   50
            Top             =   240
            Width           =   1695
         End
         Begin VB.OptionButton optRetornoDiretoria 
            Caption         =   "Retorno Diretoria"
            Height          =   195
            Left            =   10800
            TabIndex        =   49
            Top             =   240
            Width           =   1575
         End
         Begin VB.OptionButton optEnvioAs 
            Caption         =   "Envio AS"
            Height          =   195
            Left            =   1200
            TabIndex        =   48
            Top             =   600
            Width           =   1095
         End
         Begin VB.OptionButton optAutInicio 
            Caption         =   "Autorização Inicio"
            Height          =   195
            Left            =   7320
            TabIndex        =   43
            Top             =   600
            Width           =   1575
         End
         Begin VB.OptionButton optLicitacao 
            Caption         =   "Licitação"
            Height          =   195
            Left            =   5880
            TabIndex        =   42
            Top             =   600
            Width           =   975
         End
         Begin VB.OptionButton optInclusaoGpl 
            Caption         =   "Inclusão GPL"
            Height          =   195
            Left            =   3600
            TabIndex        =   41
            Top             =   600
            Width           =   1335
         End
         Begin VB.OptionButton optRetornoPrd 
            Caption         =   "Retorno PJ"
            Height          =   195
            Left            =   7320
            TabIndex        =   40
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton optEnvioDoc 
            Caption         =   "Envio para PJ"
            Height          =   195
            Left            =   5880
            TabIndex        =   39
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton optSituacaoEmDocumento 
            Caption         =   "Envio Doc. para Gerência"
            Height          =   195
            Left            =   3600
            TabIndex        =   38
            Top             =   240
            Width           =   2175
         End
         Begin VB.OptionButton optSituacaoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   120
            TabIndex        =   37
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Estrutura"
         Height          =   615
         Left            =   4245
         TabIndex        =   33
         Top             =   240
         Width           =   1215
         Begin VB.ComboBox cboEstrutura 
            Height          =   315
            ItemData        =   "ContratosListaGerencia.frx":2142
            Left            =   120
            List            =   "ContratosListaGerencia.frx":2144
            Sorted          =   -1  'True
            TabIndex        =   34
            Text            =   "Todos"
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Modalidade"
         Height          =   615
         Left            =   7155
         TabIndex        =   31
         Top             =   240
         Width           =   1815
         Begin VB.ComboBox cboModalidade 
            Height          =   315
            ItemData        =   "ContratosListaGerencia.frx":2146
            Left            =   120
            List            =   "ContratosListaGerencia.frx":2148
            Sorted          =   -1  'True
            TabIndex        =   32
            Text            =   "Todos"
            Top             =   240
            Width           =   1575
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Ods"
         Height          =   615
         Left            =   3030
         TabIndex        =   26
         Top             =   240
         Width           =   1215
         Begin VB.ComboBox cboOds 
            Height          =   315
            ItemData        =   "ContratosListaGerencia.frx":214A
            Left            =   120
            List            =   "ContratosListaGerencia.frx":216C
            TabIndex        =   27
            Text            =   "Todos"
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Solicitante"
         Height          =   615
         Left            =   120
         TabIndex        =   24
         Top             =   240
         Width           =   1695
         Begin VB.ComboBox cboSolicitante 
            Height          =   315
            ItemData        =   "ContratosListaGerencia.frx":219E
            Left            =   120
            List            =   "ContratosListaGerencia.frx":21A0
            Sorted          =   -1  'True
            TabIndex        =   25
            Text            =   "Todos"
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Gestor"
         Height          =   615
         Left            =   1815
         TabIndex        =   22
         Top             =   240
         Width           =   1215
         Begin VB.ComboBox cboGestor 
            Height          =   315
            ItemData        =   "ContratosListaGerencia.frx":21A2
            Left            =   120
            List            =   "ContratosListaGerencia.frx":21C4
            Sorted          =   -1  'True
            TabIndex        =   23
            Text            =   "Todos"
            Top             =   240
            Width           =   975
         End
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "Visualizar impressão"
         Height          =   495
         Left            =   12720
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   1200
         UseMaskColor    =   -1  'True
         Width           =   1095
      End
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   375
         Left            =   12720
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   720
         UseMaskColor    =   -1  'True
         Width           =   1095
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Caption         =   "Aplicar filtros"
         Height          =   375
         Left            =   12720
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   240
         UseMaskColor    =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.Frame Frame6 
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
      Height          =   1935
      Left            =   1301
      TabIndex        =   14
      Top             =   6240
      Width           =   2295
      Begin VB.OptionButton optOrdem 
         Caption         =   "Gestor"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   44
         Top             =   1560
         Width           =   975
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Estrutura"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   35
         Top             =   1230
         Width           =   975
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Processo"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Value           =   -1  'True
         Width           =   960
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "ODS"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   16
         Top             =   570
         Width           =   735
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Data do processo"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   15
         Top             =   900
         Width           =   1575
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ContratosListaGerencia.frx":21F6
      Height          =   5535
      Left            =   0
      TabIndex        =   13
      Top             =   120
      Width           =   18255
      _ExtentX        =   32200
      _ExtentY        =   9763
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
      ColumnCount     =   17
      BeginProperty Column00 
         DataField       =   "PROCESSO"
         Caption         =   "Nº PROC"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "ODS"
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
      BeginProperty Column02 
         DataField       =   "GESTOR"
         Caption         =   "GESTOR"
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
         DataField       =   "USINA"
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
      BeginProperty Column04 
         DataField       =   "OBJETO"
         Caption         =   "DESCRIÇÃO"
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
         DataField       =   "DataLimEnvioDoc"
         Caption         =   "PREV.DOC."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column06 
         DataField       =   "DataEnvioDoc"
         Caption         =   "GESTOR"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "DataEmissaoDoc"
         Caption         =   "COORD."
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   "DataEnvioPj"
         Caption         =   "GERÊNCIA"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column09 
         DataField       =   "DataRetornoPJ"
         Caption         =   "PJ"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column10 
         DataField       =   "DataEnvioDiretoria"
         Caption         =   "DIRETORIA"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column11 
         DataField       =   "DataEnvioAS"
         Caption         =   "SUPRIM"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column12 
         DataField       =   "DataInclusaoGPL"
         Caption         =   "INICIO GPL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column13 
         DataField       =   "DataConclusaoLicitacao"
         Caption         =   "TERM GPL"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column14 
         DataField       =   "AUTORIZAÇÃO DE INÍCIO"
         Caption         =   "AUTOR INICIO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column15 
         DataField       =   "PREVISÃO DE CONCLUSÃO"
         Caption         =   "PREV CONCLUSÃO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      BeginProperty Column16 
         DataField       =   "CONCLUSÃO"
         Caption         =   "CONCLUSÃO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2505,26
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   1200,189
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   1500,095
         EndProperty
         BeginProperty Column16 
            ColumnWidth     =   1094,74
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   615
      Left            =   6236
      Picture         =   "ContratosListaGerencia.frx":220B
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Pesquisa código"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   615
      Left            =   6855
      Picture         =   "ContratosListaGerencia.frx":237D
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Filtra"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   615
      Left            =   7470
      Picture         =   "ContratosListaGerencia.frx":24EF
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Visualiza"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   615
      Left            =   11160
      Picture         =   "ContratosListaGerencia.frx":2661
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Altera registro"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnExcluir 
      Enabled         =   0   'False
      Height          =   615
      Left            =   11775
      Picture         =   "ContratosListaGerencia.frx":2763
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Exclui registro"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnSair 
      Height          =   615
      Left            =   12390
      Picture         =   "ContratosListaGerencia.frx":28D5
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Sai"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnNovoReg 
      Height          =   615
      Left            =   10545
      Picture         =   "ContratosListaGerencia.frx":29D7
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Novo registro"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   615
      Left            =   8085
      Picture         =   "ContratosListaGerencia.frx":2AD9
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Primeiro registro"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   615
      Left            =   8700
      Picture         =   "ContratosListaGerencia.frx":2BDB
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Volta um registro"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   615
      Left            =   9315
      Picture         =   "ContratosListaGerencia.frx":2D4D
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Avança um registro"
      Top             =   8385
      Width           =   615
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   615
      Left            =   9930
      Picture         =   "ContratosListaGerencia.frx":2EBF
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Último registro"
      Top             =   8385
      Width           =   615
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   5501
      TabIndex        =   0
      Text            =   "1"
      Top             =   8400
      Width           =   735
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   345
      Left            =   14040
      Top             =   8280
      Visible         =   0   'False
      Width           =   1905
      _ExtentX        =   3360
      _ExtentY        =   609
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   "Provider=SQLOLEDB.1;Password=sgcs_cem;Persist Security Info=True;User ID=cem_eng_sgcs;Initial Catalog=CEM;Data Source=SISNET"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sgcs_cem;Persist Security Info=True;User ID=cem_eng_sgcs;Initial Catalog=CEM;Data Source=SISNET"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"ContratosListaGerencia.frx":2FC1
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Total"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   13410
      TabIndex        =   30
      Top             =   5910
      Width           =   525
   End
   Begin VB.Label Label4 
      Caption         =   "PROCESSOS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   180
      Left            =   14730
      TabIndex        =   29
      Top             =   5910
      Width           =   1125
   End
   Begin VB.Label Label1 
      Caption         =   "Processo"
      Height          =   375
      Left            =   4751
      TabIndex        =   12
      Top             =   8400
      Width           =   795
   End
End
Attribute VB_Name = "frmContratosListaGerencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim booLimpar As Boolean
Dim booLocalizado As Boolean

Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo Errado

    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        edProcura.Text = Adodc1.Recordset.Fields("PROCESSO").Value
    End If
    
    Text1.Text = Adodc1.Recordset.RecordCount


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnAlterar_Click()
On Error GoTo Errado

            cOperacao = "Alterar"
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            frmContratosVisual.Adodc1.Recordset.Find "PROCESSO = " & Adodc1.Recordset.Fields("PROCESSO"), , , 1
            frmContratosVisual.Show vbModal, Me

Exit_SemErro:
    Screen.MousePointer = vbDefault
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

    Timer2.Interval = 0
    
    Screen.MousePointer = vbHourglass

    
    If contratosGerencia Then
        Me.Caption = "Gerenciar Processos de Compras ou Contratações em andamento"
        contratosFiltro = "where [CONCLUSÃO] IS NULL " & strTipoListaContratos
    Else
        Me.Caption = "Gerenciar Processos de Compras ou Contratações"
        contratosFiltro = "where PROCESSO <> 0 " & strTipoListaContratos
    End If
    
    strTitulo = ""
    strFiltro = contratosFiltro
    contratosOrdem = "order by processo"
    CampoGerencia = ""
    
    If optEmissaoDoc Then
        strFiltro = strFiltro & "and (DataLimEnvioDoc is not null and DataEnvioDoc is null) "
        strTitulo = strTitulo & "/Aguardando Envio para a Coordenação"
        contratosOrdem = "order by DataLimEnvioDoc"
        'CampoGerencia = "Text10"
    End If
    
    If optSituacaoEmDocumento Then
        strFiltro = strFiltro & "and (DataLimEnvioDoc is not null and DataEnvioDoc is not null) "
        strFiltro = strFiltro & "and (DataLimEmissaoDoc is not null and DataEmissaoDoc is null) "
        strTitulo = strTitulo & "/Aguardando Envio para a Gerência"
        contratosOrdem = "order by DataLimEmissaoDoc"
        CampoGerencia = "Text10"
    End If
    
    If optEnvioDoc Then
        strFiltro = strFiltro & "and ((DataLimEmissaoDoc is not null and DataEmissaoDoc is not null) and" & _
                                "(DataLimEnvioPJ is not null and DataEnvioPJ is null)) "
        strTitulo = strTitulo & "/Aguardando Envio ao PJ"
        contratosOrdem = "order by DataLimEnvioPJ"
        CampoGerencia = "Text12"
    End If
    
    If optRetornoPrd Then
        strFiltro = strFiltro & "and ((DataLimEmissaoDoc is not null and DataEmissaoDoc is not null) and" & _
                                "(DataLimEnvioPJ is not null and DataEnvioPJ is not null) and " & _
                                "(DataLimRetornoPJ is not null and DataRetornoPJ is null)) "
        strTitulo = strTitulo & "/Aguardando retorno PJ"
        contratosOrdem = "order by DataLimRetornoPj"
        CampoGerencia = "Text16"
    End If
    
    If optEnvioDiretoria Then
        strFiltro = strFiltro & "and ((DataLimEmissaoDoc is not null and DataEmissaoDoc is not null) and" & _
                                "(DataLimEnvioPJ is not null and DataEnvioPJ is not null) and " & _
                                "(DataLimRetornoPJ is not null and DataRetornoPJ is not null)and " & _
                                "(DataLimEnvioDiretoria is not null and DataEnvioDiretoria is null)) "
        strTitulo = strTitulo & "/Aguardando envio Diretoria"
        contratosOrdem = "order by DataLimEnvioDiretoria"
        CampoGerencia = "Text27"
    End If
    
    If optRetornoDiretoria Then
        strFiltro = strFiltro & "and ((DataLimEmissaoDoc is not null and DataEmissaoDoc is not null) and" & _
                                "(DataLimEnvioPJ is not null and DataEnvioPJ is not null) and " & _
                                "(DataLimRetornoPJ is not null and DataRetornoPJ is not null)and " & _
                                "(DataLimEnvioDiretoria is not null and DataEnvioDiretoria is not null) and " & _
                                "(DataLimRetornoDiretoria is not null and DataRetornoDiretoria is null)) "
        strTitulo = strTitulo & "/Aguardando retorno Diretoria"
        contratosOrdem = "order by DataLimRetornoDiretoria"
        CampoGerencia = "Text29"
    End If
    
    If optEnvioAs Then
        strFiltro = strFiltro & "and ((DataLimEmissaoDoc is not null and DataEmissaoDoc is not null) and" & _
                                "(DataLimEnvioPJ is not null and DataEnvioPJ is not null) and " & _
                                "(DataLimRetornoPJ is not null and DataRetornoPJ is not null) and " & _
                                "(DataLimEnvioDiretoria is not null and DataEnvioDiretoria is not null) and " & _
                                "(DataLimRetornoDiretoria is not null and DataRetornoDiretoria is not null) and " & _
                                "(DataLimEnvioAS is not null and DataEnvioAS is null)) "
        strTitulo = strTitulo & "/Aguardando envio ao AS"
        contratosOrdem = "order by DataLimEnvioAS"
        CampoGerencia = "Text25"
    End If
    
    If optInclusaoGpl Then
        strFiltro = strFiltro & "and ((DataLimEmissaoDoc is not null and DataEmissaoDoc is not null) and" & _
                                "(DataLimEnvioPJ is not null and DataEnvioPJ is not null) and " & _
                                "(DataLimRetornoPJ is not null and DataRetornoPJ is not null) and " & _
                                "(DataLimEnvioDiretoria is not null and DataEnvioDiretoria is not null) and " & _
                                "(DataLimRetornoDiretoria is not null and DataRetornoDiretoria is not null) and " & _
                                "(DataLimEnvioAS is not null and DataEnvioAS is not null)and " & _
                                "(DataLimInclusaoGpl is not null and DataInclusaoGpl is null)) "
        strTitulo = strTitulo & "/Aguardando inclusão GPL"
        contratosOrdem = "order by DataLimInclusaoGpl"
        CampoGerencia = "Text18"
    End If
    
    If optLicitacao Then
        strFiltro = strFiltro & "and ((DataLimEmissaoDoc is not null and DataEmissaoDoc is not null) and" & _
                                "(DataLimEnvioPJ is not null and DataEnvioPJ is not null) and " & _
                                "(DataLimRetornoPJ is not null and DataRetornoPJ is not null) and " & _
                                "(DataLimEnvioDiretoria is not null and DataEnvioDiretoria is not null) and " & _
                                "(DataLimRetornoDiretoria is not null and DataRetornoDiretoria is not null) and " & _
                                "(DataLimEnvioAS is not null and DataEnvioAS is not null)and " & _
                                "(DataLimInclusaoGpl is not null and DataInclusaoGpl is not null)and " & _
                                "(DataLimConclusaoLicitacao is not null and DataConclusaoLicitacao is null)) "
        strTitulo = strTitulo & "/Aguardando conclusão Licitação"
        contratosOrdem = "order by DataLimConclusaoLicitacao"
        CampoGerencia = "Text20"
    End If
    
    If optAutInicio Then
        strFiltro = strFiltro & "and ((DataLimEmissaoDoc is not null and DataEmissaoDoc is not null) and" & _
                                "(DataLimEnvioPJ is not null and DataEnvioPJ is not null) and " & _
                                "(DataLimRetornoPJ is not null and DataRetornoPJ is not null) and " & _
                                "(DataLimEnvioDiretoria is not null and DataEnvioDiretoria is not null) and " & _
                                "(DataLimRetornoDiretoria is not null and DataRetornoDiretoria is not null) and " & _
                                "(DataLimEnvioAS is not null and DataEnvioAS is not null)and " & _
                                "(DataLimInclusaoGpl is not null and DataInclusaoGpl is not null)and " & _
                                "(DataLimConclusaoLicitacao is not null and DataConclusaoLicitacao is not null)and " & _
                                "(DataLimEmissaoAutorizacao is not null and [AUTORIZAÇÃO DE INÍCIO] IS NULL)) "
        strTitulo = strTitulo & "/Aguardando Autorização de Inicio"
        contratosOrdem = "order by DataLimEmissaoAutorizacao"
        CampoGerencia = "Text22"
    End If
    
    If optEmAndamento Then
        strFiltro = strFiltro & "and ((DataLimEmissaoDoc is not null and DataEmissaoDoc is not null) and" & _
                                "(DataLimEnvioPJ is not null and DataEnvioPJ is not null) and " & _
                                "(DataLimRetornoPJ is not null and DataRetornoPJ is not null) and " & _
                                "(DataLimEnvioDiretoria is not null and DataEnvioDiretoria is not null) and " & _
                                "(DataLimRetornoDiretoria is not null and DataRetornoDiretoria is not null) and " & _
                                "(DataLimEnvioAS is not null and DataEnvioAS is not null)and " & _
                                "(DataLimInclusaoGpl is not null and DataInclusaoGpl is not null)and " & _
                                "(DataLimConclusaoLicitacao is not null and DataConclusaoLicitacao is not null)and " & _
                                "(DataLimEmissaoAutorizacao is not null and [AUTORIZAÇÃO DE INÍCIO] IS not NULL)) and " & _
                                "([CONCLUSÃO] is null) "
        strTitulo = strTitulo & "/Em Andamento"
    End If
    
    If optConcluidas.Value Then
        strFiltro = strFiltro & "and [CONCLUSÃO] is not null "
        strTitulo = strTitulo & "/Concluidas"
    End If
    
    If cboSolicitante <> "Todos" Then
        strFiltro = strFiltro & "and [RESP CONTRATAÇÃO]='" & cboSolicitante & "' "
        strTitulo = strTitulo & "/Solicitante " & cboSolicitante
    End If
    
    If cboEstrutura <> "Todos" Then
       strFiltro = strFiltro & " and usina='" & cboEstrutura & "'"
       strTitulo = strTitulo & "/Estrutura " & cboEstrutura
    End If

    If cboGestor <> "Todos" Then
       strFiltro = strFiltro & "and [gestor]='" & cboGestor & "' "
       strTitulo = strTitulo & "/Gestor " & cboGestor
    End If
    
    If cboModalidade <> "Todos" Then
       strFiltro = strFiltro & "and MODALIDADE='" & cboModalidade & "' "
       strTitulo = strTitulo & "/Modalidade " & cboModalidade
    End If
    
    If cboTipo <> "Todos" Then
       strFiltro = strFiltro & "and Tipo='" & cboTipo & "' "
       strTitulo = strTitulo & "/Tipo " & cboTipo
    End If

    If cboOds <> "Todos" Then
       strFiltro = strFiltro & "and ods=" & cboOds & " "
       strTitulo = strTitulo & "/Ods " & cboOds
       btnExportarExcel.Enabled = False
    Else
        btnExportarExcel.Enabled = True
    End If
    
    If cboAnoOrcamentario <> "Todos" Then
       strFiltro = strFiltro & "and AnoOrcamentario='" & cboAnoOrcamentario & "' "
       strTitulo = strTitulo & "/Ano Orcamentário " & cboAnoOrcamentario
    End If
    
    If cboDeptoContratante <> "Todos" Then
       strFiltro = strFiltro & "and Departamento='" & cboDeptoContratante & "' "
       strTitulo = strTitulo & "/Depto.Contratante " & cboDeptoContratante
    End If
   
    contratosFiltro = strFiltro
    
    optOrdem(1).Value = True
    
    Adodc1.RecordSource = contratosCampos & contratosTabela & contratosFiltro & contratosOrdem
    Adodc1.Refresh
    
    If Not Adodc1.Recordset.EOF Or Not Adodc1.Recordset.BOF Then
        Adodc1.Recordset.MoveLast
        Me.Caption = Me.Caption & "/" & strTitulo
    Else
        MsgBox "Não exitem ODS's com este filtro."
        Me.Caption = Me.Caption & "/" & strTitulo
    End If

    btnAplicarFiltro.BackColor = vbButtonFace

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnexcluir_Click()
On Error GoTo Errado

    If VerComando(Me.Name & ".Open", "E", True) Then
        If MsgBox("Você deseja realmente excluir um registro", vbOKCancel, "Atenção!") = vbOK Then
            Adodc1.Recordset.Delete 1
        End If
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnExportarExcel_Click()

    frmAguardeContratos.Show vbModal, Me

End Sub

Private Sub btnImprimir_Click()
On Error GoTo Errado
Dim strOrdem As String

    rsRelat.CursorLocation = adUseClient
    rsRelat.Open Adodc1.RecordSource, cnn, adOpenStatic, adLockReadOnly
    rsRelat.Sort = Adodc1.Recordset.Sort
    
    strOrdem = ""
    Select Case rsRelat.Sort
        Case Is = ""
            strOrdem = "PROCESSO"
        Case Is = "PROCESSO"
            strOrdem = "PROCESSO"
        Case Is = "ODS"
            strOrdem = "ODS"
        Case Is = "[INÍCIO DO PROCESSO]"
            strOrdem = "Início do Processo"
        Case Is = "GESTOR"
            strOrdem = "Gestor"
    End Select
    
    Set rptContratos.DataSource = rsRelat
    rptContratos.Sections("section2").Controls("lblTitulo").Caption = Me.Caption & " - Ordenado por " & strOrdem
    If CampoGerencia <> "" Then rptContratos.Sections("section1").Controls(CampoGerencia).ForeColor = vbRed
    rptContratos.Show vbModal, Me
    rsRelat.Close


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
    
    If contratosGerencia Then
        contratosFiltro = "where [CONCLUSÃO] IS NULL " & strTipoListaContratos
    Else
        contratosFiltro = "where PROCESSO <> 0 " & strTipoListaContratos
    End If

    
    strTitulo = ""

    optOrdem(1).Value = True
    cboSolicitante.Text = "Todos"
    cboGestor.Text = "Todos"
    cboOds = "Todos"
    cboEstrutura = "Todos"
    optSituacaoTodas = True
    cboAnoOrcamentario = "Todos"
    cboDeptoContratante = "Todos"
    
    Adodc1.RecordSource = contratosCampos & contratosTabela & contratosFiltro & contratosOrdem
    Adodc1.Refresh
    Adodc1.Recordset.MoveLast
    Me.Caption = "Gerenciar Processos de Compras ou Contratações em andamento"
    
    booLimpar = False
    
    
    btnAplicarFiltro.BackColor = vbButtonFace

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Contrato p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "PROCESSO ='" & cPesq & "'", , , 1
        booLocalizado = True
        If Adodc1.Recordset.EOF Then
            booLocalizado = False
            MsgBox "Desculpe-me, mas não pude localizar o Contrato " & edProcura.Text
            Adodc1.Recordset.MoveLast
        End If
    End If
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub btnNovoReg_Click()
On Error GoTo Errado

    'If VerComando(Me.Name & ".Open", "I", True) Then
        cOperacao = "Incluir"
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        frmContratosVisual.Show vbModal, Me
    'End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    Adodc1.Recordset.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnProcurarTudo_Click()
On Error GoTo Errado
    cTabela = "viewContratos"
    Set oObjeto = Me.Adodc1
    
    frmFiltro.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
End Sub

Private Sub btnUltimoReg_Click()
    Adodc1.Recordset.MoveLast
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

Private Sub btnVisualizar_Click()
On Error GoTo Err_btnVisualizar_Click

        cOperacao = "Visualizar"
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        frmContratosVisual.Adodc1.Recordset.Find "PROCESSO = " & Adodc1.Recordset.Fields("PROCESSO"), , , 1
        frmContratosVisual.Show vbModal, Me
        
Exit_btnVisualizar_Click:
        Screen.MousePointer = vbDefault
        Exit Sub
Err_btnVisualizar_Click:
    MsgBox Err.Description
    Resume Exit_btnVisualizar_Click
End Sub

Private Sub cboAnoOrcamentario_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboDeptoContratante_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboDeptoContratante_DropDown()
On Error GoTo Errado
Dim rsCombo As ADODB.Recordset

    Set rsCombo = New ADODB.Recordset
    
    With rsCombo
         'Preeche combo estrutura
        .Open "select distinct Departamento from viewContratos " & contratosFiltro & " order by Departamento", cnn, adOpenStatic, adLockReadOnly
        cboDeptoContratante.Clear
        Do While Not .EOF
            If Not IsNull(!Departamento) Then
                cboDeptoContratante.AddItem !Departamento
            End If
            .MoveNext
        Loop
        .Close
        cboDeptoContratante.AddItem "Todos"
        cboDeptoContratante = "Todos"
    End With
    
    Set rsCombo = Nothing

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboEstrutura_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboEstrutura_DropDown()
On Error GoTo Errado
Dim rsCombo As ADODB.Recordset

    Set rsCombo = New ADODB.Recordset
    
    With rsCombo
         'Preeche combo estrutura
        .Open "select distinct usina as usina from viewContratos " & contratosFiltro & " order by usina", cnn, adOpenStatic, adLockReadOnly
        cboEstrutura.Clear
        Do While Not .EOF
            If Not IsNull(!usina) Then
                cboEstrutura.AddItem !usina
            End If
            .MoveNext
        Loop
        .Close
        cboEstrutura.AddItem "Todos"
        cboEstrutura = "Todos"
    End With
    
    Set rsCombo = Nothing

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboGestor_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboModalidade_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboOds_Click()

    btnAplicarFiltro_Click

End Sub
Private Sub cboSolicitante_Click()

    btnAplicarFiltro_Click

End Sub
Private Sub cboTipo_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub DataGrid1_Click()
    'Tentei verificar a posição do registro, mas os eventos não respondem de forma
    'satisfatória, por isso controlo nos botões
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = True
End Sub

Private Sub DataGrid1_DblClick()
    btnVisualizar_Click
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Err_DataGrid1_RowColChange

    edProcura.Text = DataGrid1.Columns(0)
    
Exit_DataGrid1_RowColChange:
    Exit Sub

Err_DataGrid1_RowColChange:
    Resume Exit_DataGrid1_RowColChange
    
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

'Tratamento de erros
'On Error GoTo Errado
'
'
'Exit_SemErro:
'    Exit Sub
'Errado:
'    MsgBox Err.Description
'    Resume Exit_SemErro

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo Errado

    Select Case KeyAscii
        Case vbKeyReturn
            btnLocalizar_Click
            If booLocalizado Then btnVisualizar_Click
        Case vbKeyEscape
                Unload Me
    End Select


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub Form_Load()
On Error GoTo Errado

Dim rsCombo As New ADODB.Recordset

    Screen.MousePointer = vbHourglass
    Adodc1.ConnectionString = cStringConnect
    
    contratosCampos = "Select * "
    contratosTabela = "from viewContratos "
    
    If contratosGerencia Then
        contratosFiltro = "where [CONCLUSÃO] IS NULL " & strTipoListaContratos
    Else
        contratosFiltro = "where PROCESSO <> 0 " & strTipoListaContratos
    End If

    contratosOrdem = "order by processo"
    strTitulo = "/EM ANDAMENTO"
    
    Adodc1.RecordSource = contratosCampos & contratosTabela & contratosFiltro & contratosOrdem
    Adodc1.Refresh
    Adodc1.Recordset.Sort = "PROCESSO"
    Adodc1.Recordset.MoveLast
    cFiltroOriginal = Me.Adodc1.RecordSource
    
    Text1.Text = Adodc1.Recordset.RecordCount
     'Preeche combo SOLICITANTE
    With rsCombo
    rsCombo.Open "select distinct [RESP CONTRATAÇÃO] as SOLICITANTE from CONTRATOS " & contratosFiltro & "order by SOLICITANTE", cnn, adOpenStatic, adLockReadOnly
    cboSolicitante.Clear
    Do While Not .EOF
        If Not IsNull(!SOLICITANTE) Then
            cboSolicitante.AddItem !SOLICITANTE
        End If
        .MoveNext
    Loop
    .Close
    cboSolicitante.AddItem "Todos"
    cboSolicitante.Text = "Todos"
    End With
    
     'Preeche combo gestor
    With rsCombo
    rsCombo.Open "select distinct gestor from contratos " & contratosFiltro & "order by gestor", cnn, adOpenStatic, adLockReadOnly
    cboGestor.Clear
    Do While Not .EOF
        If Not IsNull(!gestor) Then
            cboGestor.AddItem !gestor
        End If
        .MoveNext
    Loop
    .Close
    cboGestor.AddItem "Todos"
    cboGestor.Text = "Todos"
    End With

     'Preeche combo ods
    With rsCombo
    rsCombo.Open "select distinct ods from contratos " & contratosFiltro & "order by ods", cnn, adOpenStatic, adLockReadOnly
    cboOds.Clear
    Do While Not .EOF
        If Not IsNull(!ODS) Then
            cboOds.AddItem !ODS
        End If
        .MoveNext
    Loop
    .Close
    cboOds.AddItem "Todos"
    cboOds.Text = "Todos"
    End With
    
     'Preeche combo modalidade
    With rsCombo
    rsCombo.Open "select distinct Modalidade from contratos " & contratosFiltro & "order by Modalidade", cnn, adOpenStatic, adLockReadOnly
    cboModalidade.Clear
    Do While Not .EOF
        If Not IsNull(!modalidade) Then
            cboModalidade.AddItem !modalidade
        End If
        .MoveNext
    Loop
    .Close
    cboModalidade.AddItem "Todos"
    cboModalidade.Text = "Todos"
    End With
    
     'Preeche combo anoorcamentario
    With rsCombo
    rsCombo.Open "select distinct anoorcamentario " & contratosTabela & contratosFiltro & "order by anoorcamentario", cnn, adOpenStatic, adLockReadOnly
    cboAnoOrcamentario.Clear
    Do While Not .EOF
        If Not IsNull(!anoorcamentario) Then
            cboAnoOrcamentario.AddItem !anoorcamentario
        End If
        .MoveNext
    Loop
    .Close
    cboAnoOrcamentario.AddItem "Todos"
    cboAnoOrcamentario.Text = "Todos"
    End With
    
    If contratosGerencia Then optConcluidas.Visible = False
    
    btnNovoReg.Enabled = Not cUsuarioExterno
    btnAlterar.Enabled = (Not cUsuarioExterno Or cPlanejamento)
    
    If (cPerfil = "Manutenção" Or cPerfil = "Suprimentos") Then
        btnNovoReg.Enabled = False
        btnAlterar.Enabled = False
    End If
    
    booLimpar = False

Exit_SemErro:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub mn_Click()

End Sub

Private Sub optAtrazados_Click()
On Error GoTo Errado

    If Frame5.Height = 855 Then
        Frame5.Height = 495
    End If
    
    optEmAnda.Value = True
    
    btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optConcluidas_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optEmAnda_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optAutInicio_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optEmAndamento_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optEmissaoDoc_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optEnvioAs_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optEnvioDiretoria_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optEnvioDoc_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optInclusaoGpl_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optLicitacao_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optOrdem_Click(Index As Integer)
On Error GoTo Errado

    Select Case Index
        Case Is = 0
            Adodc1.Recordset.Sort = "ODS"
        Case Is = 1
            Adodc1.Recordset.Sort = "PROCESSO"
        Case Is = 2
            Adodc1.Recordset.Sort = "[INÍCIO DO PROCESSO]"
        Case Is = 3
            Adodc1.Recordset.Sort = "USINA"
        Case Is = 4
            Adodc1.Recordset.Sort = "GESTOR"
    End Select
    
    Adodc1.Recordset.MoveLast


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub optPorPeriodo_Click()
On Error GoTo Errado

    Timer2.Interval = 500
    'dimensiona frame quando seleciona por periodo
    If optPorPeriodo.Value = True Then
        Frame5.Height = 855
        Else
        Frame5.Height = 495
    End If



Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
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

Private Sub optRetornoDiretoria_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optRetornoPrd_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub optSituacaoEmDocumento_Click()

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
    
    If Not booLimpar Then btnAplicarFiltro_Click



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
    
    If Not booLimpar Then btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optTodosPrevTerm_Click()
On Error GoTo Errado

    If Frame5.Height = 855 Then
        Frame5.Height = 495
    End If
    
    If Not booLimpar Then btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

