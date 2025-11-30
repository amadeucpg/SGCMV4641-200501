VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmFomLista 
   Caption         =   "FOM - Formulário de Oportunidade de Melhoria"
   ClientHeight    =   8835
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14670
   FillColor       =   &H8000000F&
   Icon            =   "FomLista.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   14694.4
   ScaleMode       =   0  'User
   ScaleWidth      =   14818.19
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   495
      Left            =   10920
      Top             =   4200
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   873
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
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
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
   Begin VB.CommandButton btnImprimir 
      Height          =   495
      Left            =   9435
      MaskColor       =   &H8000000F&
      Picture         =   "FomLista.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   48
      ToolTipText     =   "Visualizar impressão"
      Top             =   8235
      UseMaskColor    =   -1  'True
      Width           =   495
   End
   Begin VB.CommandButton btnExportarExcel 
      Height          =   495
      Left            =   8925
      Picture         =   "FomLista.frx":0F34
      Style           =   1  'Graphical
      TabIndex        =   47
      ToolTipText     =   "Exportar para Excel"
      Top             =   8235
      Width           =   495
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FomLista.frx":1376
      Height          =   5235
      Left            =   60
      TabIndex        =   16
      Top             =   120
      Width           =   14535
      _ExtentX        =   25638
      _ExtentY        =   9234
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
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
      ColumnCount     =   9
      BeginProperty Column00 
         DataField       =   "n_fom"
         Caption         =   "Nº FOM"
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
         DataField       =   "AREA_ATUAL"
         Caption         =   "AREA NOTIFICADA"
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
         DataField       =   "funcionario"
         Caption         =   "EMITENTE"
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
         DataField       =   "data"
         Caption         =   "DATA"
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
         DataField       =   "dt_fim"
         Caption         =   "DATA FIM"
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
         DataField       =   "equipamento"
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
      BeginProperty Column06 
         DataField       =   "local_eqpto"
         Caption         =   "LOCAL DO EQUIPAMENTO"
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
         DataField       =   "ORIGEM"
         Caption         =   "ORIGEM"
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
         DataField       =   "n_ods"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   742,162
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   3060,847
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   2272,872
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   999,857
         EndProperty
         BeginProperty Column04 
            Object.Visible         =   0   'False
            ColumnWidth     =   1076,021
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   2939,444
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   2393,702
         EndProperty
         BeginProperty Column07 
            Alignment       =   2
            ColumnWidth     =   802,864
         EndProperty
         BeginProperty Column08 
            Alignment       =   2
            ColumnWidth     =   621,332
         EndProperty
      EndProperty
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
      Left            =   11640
      TabIndex        =   44
      Text            =   "Text1"
      Top             =   5640
      Width           =   615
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
      Height          =   615
      Left            =   45
      TabIndex        =   17
      Top             =   5370
      Width           =   7935
      Begin VB.OptionButton optOrdem 
         Caption         =   "Data Conclusão"
         Height          =   255
         Index           =   4
         Left            =   5160
         TabIndex        =   50
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Origem"
         Height          =   255
         Index           =   3
         Left            =   6840
         TabIndex        =   22
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Area Notificada"
         Height          =   255
         Index           =   1
         Left            =   1020
         TabIndex        =   21
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "FOM"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Emitente"
         Height          =   255
         Index           =   2
         Left            =   2880
         TabIndex        =   19
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Data"
         Height          =   255
         Index           =   5
         Left            =   4260
         TabIndex        =   18
         Top             =   240
         Width           =   855
      End
   End
   Begin VB.Timer Timer2 
      Left            =   8040
      Top             =   5520
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   495
      Left            =   5445
      Picture         =   "FomLista.frx":138B
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Pesquisa código"
      Top             =   8235
      Width           =   495
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   495
      Left            =   5955
      Picture         =   "FomLista.frx":14FD
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Visualizar"
      Top             =   8235
      Width           =   495
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   375
      Left            =   12840
      Picture         =   "FomLista.frx":166F
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Altera registro"
      Top             =   8235
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   9930
      Picture         =   "FomLista.frx":1771
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Sai"
      Top             =   8235
      Width           =   495
   End
   Begin VB.CommandButton btnNovoReg 
      Enabled         =   0   'False
      Height          =   495
      Left            =   8430
      Picture         =   "FomLista.frx":1873
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Novo registro"
      Top             =   8235
      Width           =   495
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   495
      Left            =   6450
      Picture         =   "FomLista.frx":1975
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Primeiro registro"
      Top             =   8235
      Width           =   495
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   495
      Left            =   6945
      Picture         =   "FomLista.frx":1A77
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Volta um registro"
      Top             =   8235
      Width           =   495
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   495
      Left            =   7440
      Picture         =   "FomLista.frx":1BE9
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Avança um registro"
      Top             =   8235
      Width           =   495
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   495
      Left            =   7935
      Picture         =   "FomLista.frx":1D5B
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Último registro"
      Top             =   8235
      Width           =   495
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   4710
      TabIndex        =   0
      Text            =   "1"
      Top             =   8340
      Width           =   735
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
      Height          =   2175
      Left            =   45
      TabIndex        =   11
      Top             =   6000
      Width           =   14535
      Begin VB.Frame frmTratamento 
         Caption         =   "Tratamento"
         Height          =   495
         Left            =   7440
         TabIndex        =   55
         Top             =   240
         Width           =   3255
         Begin VB.OptionButton optTratamentoComOds 
            Caption         =   "Com ODS"
            Height          =   195
            Left            =   2040
            TabIndex        =   58
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton optTratamentoSemOds 
            Caption         =   "Sem ODS"
            Height          =   195
            Left            =   960
            TabIndex        =   57
            Top             =   240
            Width           =   1095
         End
         Begin VB.OptionButton otpTratamentoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   120
            TabIndex        =   56
            Top             =   240
            Value           =   -1  'True
            Width           =   1215
         End
      End
      Begin VB.CheckBox chkSoTS 
         Caption         =   "Somente TS"
         Height          =   195
         Left            =   9480
         TabIndex        =   53
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Frame Frame5 
         Caption         =   "Impactante"
         Height          =   615
         Left            =   120
         TabIndex        =   51
         Top             =   840
         Width           =   1335
         Begin VB.ComboBox cboImpactante 
            Height          =   315
            ItemData        =   "FomLista.frx":1E5D
            Left            =   120
            List            =   "FomLista.frx":1E5F
            TabIndex        =   52
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame12 
         Caption         =   "Local do Equipamento"
         Height          =   615
         Left            =   3000
         TabIndex        =   42
         Top             =   840
         Width           =   6105
         Begin VB.ComboBox cboEquipamento 
            Height          =   315
            ItemData        =   "FomLista.frx":1E61
            Left            =   120
            List            =   "FomLista.frx":1E63
            Sorted          =   -1  'True
            TabIndex        =   43
            Text            =   "Todos"
            Top             =   240
            Width           =   5895
         End
      End
      Begin VB.CommandButton btnFiltroAvancado 
         Caption         =   "Filtro avançado"
         Height          =   315
         Left            =   13200
         TabIndex        =   41
         Top             =   1350
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   315
         Left            =   13200
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   795
         UseMaskColor    =   -1  'True
         Width           =   1215
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Caption         =   "Aplicar filtros"
         Height          =   315
         Left            =   13200
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   240
         UseMaskColor    =   -1  'True
         Width           =   1215
      End
      Begin VB.Frame Frame11 
         Caption         =   "Data de conclusão"
         Height          =   855
         Left            =   10905
         TabIndex        =   34
         Top             =   1200
         Width           =   2265
         Begin VB.OptionButton optTodasConclusao 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   36
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optProPeriodoConclusao 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   990
            TabIndex        =   35
            Top             =   170
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtpFimConclusao 
            Height          =   255
            Left            =   1140
            TabIndex        =   37
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   140574723
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioConclusao 
            Height          =   255
            Left            =   45
            TabIndex        =   38
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   140574723
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Origem"
         Height          =   615
         Left            =   1560
         TabIndex        =   32
         Top             =   840
         Width           =   1335
         Begin VB.ComboBox cboOrigem 
            Height          =   315
            ItemData        =   "FomLista.frx":1E65
            Left            =   120
            List            =   "FomLista.frx":1E67
            Sorted          =   -1  'True
            TabIndex        =   33
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Data de abertura"
         Height          =   855
         Left            =   10920
         TabIndex        =   27
         Top             =   240
         Width           =   2265
         Begin VB.OptionButton optPorPeriodoAbertura 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   960
            TabIndex        =   31
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasAbertura 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   28
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFimAbertura 
            Height          =   255
            Left            =   1140
            TabIndex        =   29
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   147456003
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioAbertura 
            Height          =   255
            Left            =   45
            TabIndex        =   30
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   147456003
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Emitente"
         Height          =   615
         Left            =   5760
         TabIndex        =   25
         Top             =   1440
         Width           =   4935
         Begin VB.ComboBox cboResponsavel 
            Height          =   315
            ItemData        =   "FomLista.frx":1E69
            Left            =   120
            List            =   "FomLista.frx":1E6B
            Sorted          =   -1  'True
            TabIndex        =   26
            Text            =   "Todos"
            Top             =   240
            Width           =   4695
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Area Notificada"
         Height          =   615
         Left            =   120
         TabIndex        =   23
         Top             =   1440
         Width           =   5535
         Begin VB.ComboBox cboAreaNotificada 
            Height          =   315
            ItemData        =   "FomLista.frx":1E6D
            Left            =   120
            List            =   "FomLista.frx":1E6F
            Sorted          =   -1  'True
            TabIndex        =   24
            Text            =   "Todos"
            Top             =   240
            Width           =   5295
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Situação"
         Height          =   495
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   7095
         Begin VB.OptionButton optNaoRecebida 
            Caption         =   "Não Recebido"
            Height          =   195
            Left            =   1080
            TabIndex        =   54
            Top             =   240
            Width           =   1335
         End
         Begin VB.OptionButton optConcluidasAnalise 
            Caption         =   "Concluídas"
            Height          =   195
            Left            =   5760
            TabIndex        =   49
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optSituacaoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   150
            TabIndex        =   15
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optConcluidas 
            Caption         =   "Concluídas em análise"
            Height          =   195
            Left            =   3735
            TabIndex        =   14
            Top             =   240
            Width           =   1935
         End
         Begin VB.OptionButton optEmAnda 
            Caption         =   "Pendente"
            Height          =   195
            Left            =   2535
            TabIndex        =   13
            Top             =   240
            Width           =   1095
         End
      End
   End
   Begin VB.Label Label4 
      Caption         =   "FOM's"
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
      Left            =   12360
      TabIndex        =   46
      Top             =   5640
      Width           =   525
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
      Left            =   11040
      TabIndex        =   45
      Top             =   5640
      Width           =   525
   End
   Begin VB.Label Label1 
      Caption         =   "FOM"
      Height          =   255
      Left            =   4245
      TabIndex        =   10
      Top             =   8355
      Width           =   375
   End
End
Attribute VB_Name = "frmFomLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Tratamento de erros
'On Error GoTo Errado
'
'
'Exit_SemErro:
'    Exit Sub
'Errado:
'    MsgBox Err.Description
'    Resume Exit_SemErro
Dim booLimpar As Boolean

Private Sub btnAlterar_Click()
On Error GoTo Err_Sub

    cOperacao = "Alterar"
    frmOdsVisual.Show vbModal, Me
    
Exit_Err_Sub:

    Screen.MousePointer = vbDefault
    Exit Sub

Err_Sub:

    MsgBox Err.Number & "  " & Err.Description
    Resume Exit_Err_Sub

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
    Dim strSituacao As String
    
    Screen.MousePointer = vbHourglass
    
    Timer2.Interval = 0
    Me.Caption = "FOM - Formulário de Oportunidade de Melhoria"
    strTitulo = ""
    strFiltro = ""
    fomFiltro = "where Area <> '' and data > '04/17/2016'"
    'fomFiltro = "where Area <> ''"
    
    If cboImpactante <> "Todos" Then
        If cboImpactante = "em branco" Then
            strFiltro = strFiltro & " and impactante is null "
        Else
            strFiltro = strFiltro & " and impactante='" & Trim(cboImpactante) & "'"
            strTitulo = strTitulo & "/Impactante " & Trim(cboImpactante)
        End If
    End If
    
    If optNaoRecebida.Value Then
        strSituacao = "NÃO RECEBIDO"
        strFiltro = strFiltro & " and n_recebido='" & strSituacao & "'"
        strTitulo = "/Não Recebido"
    End If
    If optEmAnda.Value Then
        strSituacao = "PENDENTE"
        strFiltro = strFiltro & " and concluido='" & strSituacao & "'"
        strTitulo = "/Pendente"
    End If
    If optConcluidas.Value Then
        strSituacao = "CONCLUIDO"
        strFiltro = strFiltro & " and concluido='" & strSituacao & "'"
        strTitulo = strTitulo & "/Concluidas em analise"
    End If
    If optConcluidasAnalise.Value Then
        strSituacao = "CONCLUIDO ANALISE"
        strFiltro = strFiltro & " and concluido='" & strSituacao & "'"
        strTitulo = strTitulo & "/Concluidas"
    End If
    

    If cboResponsavel <> "Todos" Then
        strFiltro = strFiltro & " and funcionario='" & cboResponsavel & "'"
        strTitulo = strTitulo & "/Emitente " & cboResponsavel
    End If

    If cboAreaNotificada <> "Todos" Then
        strFiltro = strFiltro & " and AREA_ATUAL='" & cboAreaNotificada & "'"
        strTitulo = strTitulo & "/Area Notificada " & cboAreaNotificada
    End If

    If cboOrigem <> "Todos" Then
       strFiltro = strFiltro & " and Origem=" & cboOrigem
       strTitulo = strTitulo & "/Origem " & cboOrigem
    End If

    If cboEquipamento <> "Todos" Then
       strFiltro = strFiltro & " and Local_Eqpto='" & cboEquipamento & "'"
       strTitulo = strTitulo & "/Local do Equipamento " & cboEquipamento
    End If

    '**************************************************************
    'Tratar datas para adequar ao padrão do sql server
        strData = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
        strDataInicioAbertura = Month(Me.dtpInicioAbertura) & "/" & Day(Me.dtpInicioAbertura) & "/" & Year(Me.dtpInicioAbertura)
        strDataFimAbertura = Month(Me.dtpFimAbertura) & "/" & Day(Me.dtpFimAbertura) & "/" & Year(Me.dtpFimAbertura)
        strDataInicioConclusao = Month(Me.dtpInicioConclusao) & "/" & Day(Me.dtpInicioConclusao) & "/" & Year(Me.dtpInicioConclusao)
        strDataFimConclusao = Month(Me.dtpFimConclusao) & "/" & Day(Me.dtpFimConclusao) & "/" & Year(Me.dtpFimConclusao)
    '***********************************************************

    If optPorPeriodoAbertura.Value Then
        strFiltro = strFiltro & " and data >='" & strDataInicioAbertura & "' AND data <='" & strDataFimAbertura & "'"
        strTitulo = strTitulo & "/Por periodo de Abertura de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If

    If optProPeriodoConclusao.Value Then
        strFiltro = strFiltro & " and dt_fim >='" & strDataInicioConclusao & "' AND dt_fim <='" & strDataFimConclusao & "'"
        strTitulo = strTitulo & "/Por periodo de Conclusão de " & dtpInicioConclusao & " até " & dtpFimConclusao
    End If
    
    If chkSoTS Then
        strFiltro = strFiltro & " and (AREA_ATUAL <> 'ADM - MEIO AMBIENTE' and AREA_ATUAL <> 'ADM - GERÊNCIA' and AREA_ATUAL <> 'PROJ - PROJETOS' " & _
        "and AREA_ATUAL <> 'ADM - MEIO AMBIENTE' and AREA_ATUAL <> 'ADM - ADMINISTRAÇÃO' and AREA_ATUAL <> 'ADM - ADMINISTRAÇÃO - TOH' " & _
        "and AREA_ATUAL <> 'ADM - GERÊMCIA DE OPERAÇÃO - TOH' and AREA_ATUAL <> 'ADM - SAÚDE E SEGURANÇA DO TRABALHO' " & _
        "and AREA_ATUAL <> 'ADM - SAÚDE E SEGURANÇA DO TRABALHO - UHB' and AREA_ATUAL <> 'ADM - SEGURANÇA DO TRABALHO' and AREA_ATUAL <> 'ADM - SEGURANÇA PATRIMONIAL' " & _
        "and AREA_ATUAL <> 'ADM - VEÍCULOS' and AREA_ATUAL <> 'CIPA' and AREA_ATUAL <> 'ENG - CIVIL' and AREA_ATUAL <> 'ENG - ELÉTRICA' " & _
        "and AREA_ATUAL <> 'ENG - ENGENHARIA' and AREA_ATUAL <> 'ENG - MECÂNICA' and AREA_ATUAL <> 'ENG - OPERAÇÃO' and AREA_ATUAL <> 'ENG-OPE - ENGENHARIA DE OPERAÇÃO' " & _
        "and AREA_ATUAL <> 'OPE - ENGENHARIA DE OPERAÇÃO - TOH' and AREA_ATUAL <> 'OPE - OPERAÇÃO' and AREA_ATUAL <> 'OPE - OPERAÇÃO - TOH' " & _
        "and AREA_ATUAL <> 'PI- AS - BARRAGEM REGULADORA' and AREA_ATUAL <> 'PI- AS - BARRAGEM REGULADORA - TOH' and AREA_ATUAL <> 'PI-AS - PLANO INCLINADO - ALTO DA SERRA' " & _
        "and AREA_ATUAL <> 'PI-AS - PLANO INCLINADO/ALTO DA SERRA' and AREA_ATUAL <> 'PROJ - PLANEJAMENTO E SUPORTE TÉCNICO' " & _
        "and AREA_ATUAL <> 'PROJ - PLANEJAMENTO E SUPORTE TÉCNICO - UHB' and AREA_ATUAL <> 'SGQ - SECRETARIA DE GESTÃO DA QUALIDADE'" & _
        "and AREA_ATUAL <> 'SGQ - SECRETARIA DE GESTÃO DA QUALIDADE - UHB')"
        strTitulo = strTitulo & "/só TS"
    End If
    
    If optTratamentoSemOds Then
        strFiltro = strFiltro & " and n_ods is null "
        strTitulo = strTitulo & "/sem ODS"
    End If
    If optTratamentoComOds Then
        strFiltro = strFiltro & " and n_ods is not null "
        strTitulo = strTitulo & "/com ODS"
    End If
    
    fomFiltro = fomFiltro & strFiltro
    
    optOrdem(0).Value = True
    
    With rstFom
        If .State = adStateOpen Then .Close
        .Open fomCampos & fomTabela & fomFiltro & fomOrdem, cnnFom, adOpenStatic, adLockReadOnly
        
        Set DataGrid1.DataSource = rstFom
        
        If Not .EOF Or Not .BOF Then
            .MoveLast
            Me.Caption = Me.Caption & "/" & strTitulo
            Text1.Text = .RecordCount
        Else
            MsgBox "Não exitem ODS's com este filtro."
            Me.Caption = Me.Caption & "/" & strTitulo
            Text1.Text = .RecordCount
        End If
    End With
    
    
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

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnExportarExcel_Click()

    frmAguarde.Show vbModal, Me
    
End Sub

Private Sub btnFiltroAvancado_Click()

    frmFiltroAvancado.Show vbModal

End Sub

Private Sub btnImprimir_Click()
On Error GoTo Errado
Dim strOrdem As String
Dim ImpressoraPadrao As String

    If Timer2.Interval = 500 Then
        If MsgBox("O filtro selecionado não foi aplicado." & vbCrLf & _
                    "Deseja visualizar a impressão assim mesmo?", vbYesNo + vbCritical, "Alerta-Cem") = vbYes Then
        Else
            MsgBox "Então click no botão piscante 'Aplicar filtros'" & vbCrLf & _
                    "e depois no botão 'Visualizar impressão'."
            Exit Sub
        End If
    End If
    
    rsRelat.CursorLocation = adUseClient
    rsRelat.Open rstFom.Source, cnnFom, adOpenStatic, adLockReadOnly
    rsRelat.Sort = rstFom.Sort
    
    strOrdem = ""
    Select Case rsRelat.Sort
        Case Is = ""
            strOrdem = "FOM"
        Case Is = "n_fom"
            strOrdem = "FOM"
        Case Is = "Area"
            strOrdem = "Area Notificada"
        Case Is = "funcionario"
            strOrdem = "Emitente"
        Case Is = "Origem"
            strOrdem = "Origem"
        Case Is = "dt_fim"
            strOrdem = "Data de conclusão"
        Case Is = "USINA"
            strOrdem = "data"
    End Select
    
    Set rptRelatorioFom.DataSource = rsRelat
      
    rptRelatorioFom.Sections("section2").Controls("lblTitulo").Caption = Me.Caption & " - Ordenado por " & strOrdem
    
    rptRelatorioFom.Show vbModal
    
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
    
    optSituacaoTodas.Value = True
    optTodasConclusao.Value = True
    optTodasAbertura.Value = True
    optOrdem(0).Value = True
    otpTratamentoTodas.Value = True
    cboResponsavel.Text = "Todos"
    cboAreaNotificada.Text = "Todos"
    cboOrigem = "Todos"
    cboEquipamento = "Todos"
    cboImpactante = "Todos"
    chkSoTS = False
    
    fomFiltro = "where Area <> ''"
    
    With rstFom
        If .State = adStateOpen Then .Close
        .Open fomCampos & fomTabela & fomFiltro & fomOrdem, cnnFom, adOpenStatic, adLockReadOnly
        Set DataGrid1.DataSource = rstFom
        .MoveLast
        Me.Caption = "FOM - Formulário de Oportunidade de Melhoria"
        Text1.Text = .RecordCount
    End With
    
    booLimpar = False
    
    Screen.MousePointer = vbDefault
    
    btnAplicarFiltro.BackColor = vbButtonFace

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If edProcura.Text <> "" Then
        If IsNull(edProcura) Then
            MsgBox "Desculpe-me, mas você não digitou o número da FOM p/ eu procurar"
            edProcura.SetFocus
        Else
            cPesq = edProcura.Text
            rstFom.Find "n_fom ='" & cPesq & "'", , , 1
            DataGrid1.SelBookmarks.Add rstFom.Bookmark
    
            If rstFom.EOF Then
                MsgBox "Desculpe-me, mas não pude localizar a FOM " & edProcura.Text
                rstFom.MoveLast
            End If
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
        
    If cPlanejamento Then
        cOperacao = "Incluir"
        frmOdsVisual.Show vbModal, Me
    Else
        MsgBox "Voce não tem permissão para abrir ODS. Favor entrar em contato com o PCM." & vbCrLf & _
                "A abertura de ODS's está centralizada na Area de Planejamento.", vbInformation, "CEM-VB"
        Exit Sub
    End If
                

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnPDF_Click()
On Error GoTo Errado
Dim strOrdem As String
Dim ImpressoraPadrao As String

    If Timer2.Interval = 500 Then
        If MsgBox("O filtro selecionado não foi aplicado." & vbCrLf & _
                    "Deseja visualizar a impressão assim mesmo?", vbYesNo + vbCritical, "Alerta-Cem") = vbYes Then
        Else
            MsgBox "Então click no botão piscante 'Aplicar filtros'" & vbCrLf & _
                    "e depois no botão 'Visualizar impressão'."
            Exit Sub
        End If
    End If
    
    rsRelat.CursorLocation = adUseClient
    rsRelat.Open rstFom.Source, cnn, adOpenStatic, adLockReadOnly
    rsRelat.Sort = rstFom.Sort
    
    strOrdem = ""
    Select Case rsRelat.Sort
        Case Is = ""
            strOrdem = "ODS"
        Case Is = "ODS"
            strOrdem = "ODS"
        Case Is = "ARQUIVO"
            strOrdem = "Titular"
        Case Is = "PEDS"
            strOrdem = "Cliente"
        Case Is = "PEDD"
            strOrdem = "Data de abertura"
        Case Is = "PFECH"
            strOrdem = "Previsão de conclusão"
        Case Is = "USINA"
            strOrdem = "Estrutura"
        Case Is = "FECHA"
            strOrdem = "Conclusão"
    End Select
    
    
    Set rptRelatorioFom.DataSource = rsRelat
      
    rptRelatorioFom.Sections("section2").Controls("lblTitulo").Caption = Me.Caption & " - Ordenado por " & strOrdem
    
    ImpressoraPadrao = PegaImpressoraPadrao
    MudaImpressoraPadrao ("PDFCreator")
    rptRelatorioFom.PrintReport
    Printer.EndDoc
    Unload rptRelatorioFom
    'rptRelatorioFom.Show vbModal
    MudaImpressoraPadrao (ImpressoraPadrao)
    rsRelat.Close


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstFom.MoveFirst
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

Private Sub btnProcurarTudo_Click()
On Error GoTo Errado
    cTabela = "ODS"
    Set oObjeto = rstFom

    frmFiltro.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    If rstFom.AbsolutePosition <> 1 Then
        rstFom.MovePrevious
        btnAvancaReg.Enabled = True
        btnUltimoReg.Enabled = True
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
On Error GoTo Errado

    If rstFom.AbsolutePosition <> rstFom.RecordCount Then
        rstFom.MoveNext
        btnVoltaReg.Enabled = True
        btnPrimeiroReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstFom.MoveLast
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
On Error GoTo Err_btnVisualizar_Click

    strFomOperacao = "Visualizar"
    intNumeroFom = rstFom!n_fom
    frmFomVisual.Show vbModal, Me
    
Exit_btnVisualizar_Click:
    Exit Sub

Err_btnVisualizar_Click:
    MsgBox Err.Description
    Resume Exit_btnVisualizar_Click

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
Private Sub cboAreaNotificada_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboAreaNotificada_DropDown()
On Error GoTo Errado

    Set rsCombo = New ADODB.Recordset
     'Preeche combo area notificada
    With rsCombo
    .Open "select distinct AREA_ATUAL " & fomTabela & fomFiltro & "order by AREA_ATUAL", cnnFom, adOpenStatic, adLockReadOnly
    cboAreaNotificada.Clear
    Do While Not .EOF
        If Not IsNull(!AREA_ATUAL) Then
            cboAreaNotificada.AddItem !AREA_ATUAL
        End If
        .MoveNext
    Loop
    .Close
    End With
    cboAreaNotificada.AddItem "Todos"
    cboAreaNotificada = "Todos"
    Set rsCombo = Nothing
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboEquipamento_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboEquipamento_DropDown()
On Error GoTo Errado

    Set rsCombo = New ADODB.Recordset
    With rsCombo
     'Preeche combo equipamento
    .Open "select distinct Local_Eqpto " & fomTabela & fomFiltro & "order by Local_Eqpto", cnnFom, adOpenStatic, adLockReadOnly
    cboEquipamento.Clear
    Do While Not .EOF
        If Not IsNull(!Local_Eqpto) Then
            cboEquipamento.AddItem !Local_Eqpto
        End If
        .MoveNext
    Loop
    .Close
    cboEquipamento.AddItem "Todos"
    cboEquipamento = "Todos"
    End With
    Set rsCombo = Nothing

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboImpactante_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboImpactante_DropDown()
On Error GoTo Errado

Screen.MousePointer = vbHourglass

    Set rsCombo = New ADODB.Recordset
    With rsCombo
      'Preeche combo origem
    .Open "select distinct impactante " & fomTabela & fomFiltro & " order by impactante", cnnFom, adOpenStatic, adLockReadOnly
    cboImpactante.Clear
    Do While Not .EOF
        If Not IsNull(!impactante) Then
            cboImpactante.AddItem !impactante
        Else
            cboImpactante.AddItem "em branco"
        End If
        .MoveNext
    Loop
    .Close
    cboImpactante.AddItem "Todos"
    cboImpactante = "Todos"
    End With
    Set rsCombo = Nothing
    
Screen.MousePointer = vbDefault

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboNumeroFom_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbEnter Then btnAplicarFiltro_Click
    
End Sub

Private Sub cboOrigem_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboOrigem_DropDown()
On Error GoTo Errado

    Set rsCombo = New ADODB.Recordset
    With rsCombo
      'Preeche combo origem
    .Open "select distinct Origem " & fomTabela & fomFiltro & "order by Origem", cnnFom, adOpenStatic, adLockReadOnly
    cboOrigem.Clear
    Do While Not .EOF
        If Not IsNull(!origem) Then
            cboOrigem.AddItem !origem
        End If
        .MoveNext
    Loop
    .Close
    cboOrigem.AddItem "Todos"
    cboOrigem = "Todos"
    End With
    Set rsCombo = Nothing

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboResponsavel_Change()
On Error GoTo Errado

    If cboResponsavel <> "Todos" Then Timer2.Interval = 500

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub cboResponsavel_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboTurma_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboUnidade_Change()
On Error GoTo Errado

    If cboUnidade <> "Todos" Then Timer2.Interval = 500

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub

Private Sub cboUnidade_Click()

    btnAplicarFiltro_Click

End Sub


Private Sub chkAguardandoRelatorio_Click()
On Error GoTo Errado

    If Not booLimpar Then btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub chkIndisponivel_Click()
On Error GoTo Errado

    If Not booLimpar Then btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub chkSemLM_Click()
On Error GoTo Errado

    If Not booLimpar Then btnAplicarFiltro_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboResponsavel_DropDown()
On Error GoTo Errado

    Set rsCombo = New ADODB.Recordset
     'Preeche combo area notificada
    With rsCombo
     'Preeche combo emitente
    .Open "select distinct funcionario " & fomTabela & fomFiltro & "order by funcionario", cnnFom, adOpenStatic, adLockReadOnly
    cboResponsavel.Clear
    Do While Not .EOF
        If Not IsNull(!funcionario) Then
            cboResponsavel.AddItem !funcionario
        End If
        .MoveNext
    Loop
    .Close
    End With
    cboResponsavel.AddItem "Todos"
    cboResponsavel = "Todos"

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub chkSemOds_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub chkSoTS_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub DataGrid1_Click()
On Error GoTo Errado
    'Tentei verificar a posição do registro, mas os eventos não respondem de forma
    'satisfatória, por isso controlo nos botões
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = True


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub DataGrid1_DblClick()
On Error GoTo Errado

    btnVisualizar_Click


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    On Error GoTo Err_DataGrid1_RowColChange
    edProcura.Text = DataGrid1.Columns(0)
    cODS = DataGrid1.Columns(0)

Exit_DataGrid1_RowColChange:
    Exit Sub

Err_DataGrid1_RowColChange:
    Resume Exit_DataGrid1_RowColChange

End Sub


Private Sub dtpFim_Change()

    Timer2.Interval = 500

End Sub

Private Sub dtpFimAbertura_Change()
    Timer2.Interval = 500

End Sub

Private Sub dtpFimConclusao_Change()

    Timer2.Interval = 500

End Sub

Private Sub dtpInicio_Change()

    Timer2.Interval = 500

End Sub

Private Sub dtpInicioAbertura_Change()
    Timer2.Interval = 500

End Sub

Private Sub dtpInicioConclusao_Change()
    Timer2.Interval = 500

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

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo Errado

    
    
    Select Case KeyAscii
        Case vbKeyReturn
            btnLocalizar_Click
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
Dim rsCombo As ADODB.Recordset
Dim rstVerifica As ADODB.Recordset
    'tempo1! = Timer
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    
    
    If cnnFom.State = adStateClosed Then cnnFom.Open strConnectFom

    'Me.Caption = strCaptionLista
    
    'abrir recordset fom's
    fomCampos = "Select * "
    fomTabela = "from TAB_VW_TRANSFERENCIA "
    fomFiltro = "where Area <> '' and data > '04/17/2016'"
    'fomFiltro = "where Area <> ''"
    fomOrdem = " order by n_fom"
    
    Set rstFom = New ADODB.Recordset
    
    With rstFom
        .CursorLocation = adUseClient
        .Open fomCampos & fomTabela & fomFiltro & fomOrdem, cnnFom, adOpenStatic, adLockReadOnly
        .MoveLast
        Text1.Text = .RecordCount
        edProcura.Text = !n_fom
        cFiltroOriginal = .Source
    End With
   
    Set DataGrid1.DataSource = rstFom

    Frame8.Height = 495
    dtpInicioAbertura.Value = Date
    dtpFimAbertura.Value = Date
    
    Frame11.Height = 495
    dtpInicioConclusao.Value = Date
    dtpFimConclusao.Value = Date
    
    booLimpar = False

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    If IsLoaded("frmFiltroAvancado") Then
        Unload frmFiltroAvancado
    End If
    
    If rstFom.State = adStateOpen Then rstFom.Close
    Set rstFom = Nothing
    cnnFom.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub lblGuiaRecusada_Click()
On Error GoTo Errado

    cCampos = "SELECT ods.*, relatorioods.* "
    cTabela = "FROM RelatorioOds INNER JOIN ODS ON RelatorioOds.Ods = ODS.ODS "
    cFiltro = "where recusada <>0 and relemitido <>0 "
    cOrdem = "ORDER BY recusa"

    rstGuiaEntrega.Open cCampos + cTabela + cFiltro + cOrdem, cnn, adOpenStatic, adLockReadOnly
    
    If Not rstGuiaEntrega.EOF Then rstGuiaEntrega.MoveLast
    
    frmGuiasLista.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub lblPedidoLiberado_Click()
On Error GoTo Errado
     
     With rstPedidos
         If .State = adStateOpen Then .Close
    
         .CursorLocation = adUseClient
         If Not cTermica Then
            .Open "SELECT * FROM pedidoslt WHERE LIBERADO <> 0 ORDER BY EMISSAO", cnn, adOpenKeyset, adLockOptimistic
         Else
            .Open "SELECT * FROM pedidostermo WHERE visto <> 0 AND (ODS_GERADA IS NULL) ORDER BY PEDIDO", cnn, adOpenStatic, adLockReadOnly
            cCampos = "Select * "
            cTabela = "from PedidosTermo "
            cFiltro = "where emissao >'" & Format(DateAdd("yyyy", -3, Date), "mm/dd/yyyy") & "'"
            cOrdem = " order by pedido"
         End If
         
         If Not .EOF Or Not .BOF Then
          .MoveLast
         Else
          MsgBox "Não existem pedidos para serem exibidos"
          Exit Sub
         End If
    End With
    
    If Not cTermica Then
    frmPedidosLista.optPedidosSemOds.Value = True
    frmPedidosLista.Show vbModal, Me
    Else
    frmPedidosListaLt.Show vbModal, Me
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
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

Private Sub optConcluidasAnalise_Click()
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


Private Sub optNaoRecebida_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optOrdem_Click(Index As Integer)

With rstFom
    Select Case Index
        Case Is = 0
            .Sort = "n_fom"
        Case Is = 1
            .Sort = "Area"
        Case Is = 2
            .Sort = "funcionario"
        Case Is = 3
            .Sort = "Origem"
        Case Is = 4
            .Sort = "dt_fim"
        Case Is = 5
            .Sort = "data"
    End Select
    
    .MoveLast
End With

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

Private Sub Timer1_Timer()
On Error GoTo Errado

    lblPedidoLiberado.Visible = Not lblPedidoLiberado.Visible


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub optTratamentoComOds_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub optTratamentoSemOds_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub otpTratamentoTodas_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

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

Private Sub Timer3_Timer()
On Error GoTo Errado

    lblGuiaRecusada.Visible = Not lblGuiaRecusada.Visible

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
