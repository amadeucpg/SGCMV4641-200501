VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmComprasLista 
   Caption         =   "Compras"
   ClientHeight    =   7650
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12285
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7650
   ScaleWidth      =   12285
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer2 
      Left            =   240
      Top             =   7200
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
      Height          =   1815
      Left            =   0
      TabIndex        =   45
      Top             =   5280
      Width           =   1815
      Begin VB.OptionButton optOrdem 
         Caption         =   "Data do processo"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   48
         Top             =   1200
         Width           =   1575
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "ODS"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   47
         Top             =   480
         Width           =   855
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Processo"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   46
         Top             =   840
         Value           =   -1  'True
         Width           =   1200
      End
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
      Height          =   1815
      Left            =   1920
      TabIndex        =   15
      Top             =   5280
      Width           =   10335
      Begin VB.Frame Frame11 
         Caption         =   "Data de conclusão"
         Height          =   855
         Left            =   6270
         TabIndex        =   40
         Top             =   840
         Width           =   2505
         Begin VB.OptionButton optTodasConclusao 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   42
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optProPeriodoConclusao 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1110
            TabIndex        =   41
            Top             =   170
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtpFimConclusao 
            Height          =   255
            Left            =   1260
            TabIndex        =   43
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   38338561
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioConclusao 
            Height          =   255
            Left            =   45
            TabIndex        =   44
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   38338563
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Data de Inicio"
         Height          =   855
         Left            =   3550
         TabIndex        =   35
         Top             =   840
         Width           =   2505
         Begin VB.OptionButton optPorPeriodoAbertura 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   1080
            TabIndex        =   37
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasAbertura 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   36
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFimAbertura 
            Height          =   255
            Left            =   1260
            TabIndex        =   38
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   38338561
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioAbertura 
            Height          =   255
            Left            =   45
            TabIndex        =   39
            Top             =   525
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   450
            _Version        =   393216
            Format          =   38338563
            CurrentDate     =   39736
         End
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Caption         =   "Aplicar filtros"
         Height          =   375
         Left            =   8880
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   240
         UseMaskColor    =   -1  'True
         Width           =   1335
      End
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   375
         Left            =   8880
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   33
         Top             =   720
         UseMaskColor    =   -1  'True
         Width           =   1335
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "Visualizar impressão"
         Height          =   495
         Left            =   8880
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   1200
         UseMaskColor    =   -1  'True
         Width           =   1335
      End
      Begin VB.Frame Frame4 
         Caption         =   "Comprador"
         Height          =   615
         Left            =   6000
         TabIndex        =   30
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboComprador 
            Height          =   315
            ItemData        =   "ComprasLista.frx":0000
            Left            =   120
            List            =   "ComprasLista.frx":0022
            Sorted          =   -1  'True
            TabIndex        =   31
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Data Limite para Compra"
         Height          =   855
         Left            =   120
         TabIndex        =   24
         Top             =   840
         Width           =   3345
         Begin VB.OptionButton optTodosPrevTerm 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   27
            Top             =   210
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optPorPeriodo 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   2070
            TabIndex        =   26
            Top             =   210
            Width           =   1215
         End
         Begin VB.OptionButton optAtrazados 
            Caption         =   "Atrasados"
            Height          =   255
            Left            =   975
            TabIndex        =   25
            Top             =   210
            Width           =   1095
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   255
            Left            =   1740
            TabIndex        =   28
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   38338561
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   255
            Left            =   285
            TabIndex        =   29
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   38338563
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Situação"
         Height          =   495
         Left            =   120
         TabIndex        =   20
         Top             =   240
         Width           =   3735
         Begin VB.OptionButton optSituacaoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   150
            TabIndex        =   23
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optConcluidas 
            Caption         =   "Concluídas"
            Height          =   195
            Left            =   2460
            TabIndex        =   22
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optEmAnda 
            Caption         =   "Em andamento"
            Height          =   195
            Left            =   1005
            TabIndex        =   21
            Top             =   240
            Width           =   1455
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Solicitante"
         Height          =   615
         Left            =   3960
         TabIndex        =   18
         Top             =   240
         Width           =   1935
         Begin VB.ComboBox cboSolicitante 
            Height          =   315
            ItemData        =   "ComprasLista.frx":0054
            Left            =   120
            List            =   "ComprasLista.frx":0056
            Sorted          =   -1  'True
            TabIndex        =   19
            Text            =   "Todos"
            Top             =   240
            Width           =   1695
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Ods"
         Height          =   615
         Left            =   7440
         TabIndex        =   16
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboOds 
            Height          =   315
            ItemData        =   "ComprasLista.frx":0058
            Left            =   120
            List            =   "ComprasLista.frx":007A
            TabIndex        =   17
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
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
      Left            =   9720
      TabIndex        =   14
      Text            =   "Text1"
      Top             =   5040
      Width           =   615
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   6270
      Picture         =   "ComprasLista.frx":00AC
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Último registro"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   5895
      Picture         =   "ComprasLista.frx":01AE
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Avança um registro"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   5535
      Picture         =   "ComprasLista.frx":0320
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Volta um registro"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   5160
      Picture         =   "ComprasLista.frx":0492
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Primeiro registro"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnNovoReg 
      Enabled         =   0   'False
      Height          =   375
      Left            =   6645
      Picture         =   "ComprasLista.frx":0594
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Novo registro"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   7740
      Picture         =   "ComprasLista.frx":0696
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Sai"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnExcluir 
      Enabled         =   0   'False
      Height          =   375
      Left            =   7380
      Picture         =   "ComprasLista.frx":0798
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Exclui registro"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnAlterar 
      Enabled         =   0   'False
      Height          =   375
      Left            =   7005
      Picture         =   "ComprasLista.frx":090A
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Altera registro"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   375
      Left            =   4785
      Picture         =   "ComprasLista.frx":0A0C
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Visualiza"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   375
      Left            =   4425
      Picture         =   "ComprasLista.frx":0B7E
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Filtra"
      Top             =   7185
      Width           =   375
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   4050
      Picture         =   "ComprasLista.frx":0CF0
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Pesquisa código"
      Top             =   7185
      Width           =   375
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ComprasLista.frx":0E62
      Height          =   4935
      Left            =   15
      TabIndex        =   12
      Top             =   90
      Width           =   12240
      _ExtentX        =   21590
      _ExtentY        =   8705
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
      ColumnCount     =   14
      BeginProperty Column00 
         DataField       =   "PROCESSO"
         Caption         =   "Processo"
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
         DataField       =   "SOLICITANTE"
         Caption         =   "Solicitante"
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
         DataField       =   "DESCRIÇÃO DO ITEM"
         Caption         =   "Descrição"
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
         DataField       =   "QUANTIDADE"
         Caption         =   "Quantidade"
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
         Caption         =   "Unidade"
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
         DataField       =   "INÍCIO DO PROCESSO"
         Caption         =   "Data Emissão"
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
         DataField       =   "LIMITE PARA COMPRA"
         Caption         =   "Data Limite Cpra"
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
         DataField       =   "REQUISIÇÃO"
         Caption         =   "Requisição"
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
         DataField       =   "PEDIDO"
         Caption         =   "Pedido"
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
         DataField       =   "FORNECEDOR"
         Caption         =   "Fornecedor"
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
         DataField       =   "PREÇO"
         Caption         =   "Preço"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
      EndProperty
      BeginProperty Column12 
         DataField       =   "SITUAÇÃO"
         Caption         =   "Situação"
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
         DataField       =   "JUSTIFICATIVA"
         Caption         =   "Justificativa"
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
            ColumnWidth     =   1019,906
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   3449,764
         EndProperty
         BeginProperty Column04 
            Object.Visible         =   0   'False
            ColumnWidth     =   884,976
         EndProperty
         BeginProperty Column05 
            Object.Visible         =   0   'False
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1124,787
         EndProperty
         BeginProperty Column07 
            Object.Visible         =   0   'False
            ColumnWidth     =   1289,764
         EndProperty
         BeginProperty Column08 
            Object.Visible         =   0   'False
            ColumnWidth     =   1560,189
         EndProperty
         BeginProperty Column09 
            Object.Visible         =   0   'False
            ColumnWidth     =   1184,882
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1049,953
         EndProperty
         BeginProperty Column11 
            Alignment       =   3
            ColumnWidth     =   1484,787
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   6644,977
         EndProperty
      EndProperty
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   3300
      TabIndex        =   0
      Text            =   "1"
      Top             =   7200
      Width           =   735
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   345
      Left            =   8730
      Top             =   7155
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
      CommandType     =   1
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
      Left            =   10440
      TabIndex        =   50
      Top             =   5040
      Width           =   1125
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
      Left            =   9120
      TabIndex        =   49
      Top             =   5040
      Width           =   525
   End
   Begin VB.Label Label1 
      Caption         =   "Processo"
      Height          =   375
      Left            =   2535
      TabIndex        =   13
      Top             =   7200
      Width           =   795
   End
End
Attribute VB_Name = "frmComprasLista"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim booLimpar As Boolean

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

    If Not EmUso("" & Adodc1.Recordset.Fields("SIGLA").Value, Adodc1) Then
        'If VerComando(Me.Name & ".Open", "A", True) Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            cOperacao = "Alterar"
            frmComprasVisual.Adodc1.Recordset.Find "PROCESSO = " & Adodc1.Recordset.Fields("PROCESSO"), , , 1
            frmComprasVisual.Show vbModal, Me
            Adodc1.Recordset.Fields("SIGLA").Value = ""
            Adodc1.Recordset.Update
        'End If
    End If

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
    Dim strTitulo As String

    Timer2.Interval = 0
    Me.Caption = "COMPRAS"
    strTitulo = ""
    strFiltro = "Select * From Compras WHERE [INÍCIO DO PROCESSO]>'" & Format(DateAdd("yyyy", -4, Date), "mm/dd/yyyy") & "'"
    
    If optEmAnda.Value Then
        strFiltro = strFiltro & " and [CONCLUSÃO] is null"
        strTitulo = "/Em andamento"
    End If
    If optConcluidas.Value Then
        strFiltro = strFiltro & " and [CONCLUSÃO] is not null"
        strTitulo = strTitulo & "/Concluidas"
    End If
    
    
    If cboSolicitante <> "Todos" Then
        strFiltro = strFiltro & " and SOLICITANTE='" & cboSolicitante & "'"
        strTitulo = strTitulo & "/Solicitante " & cboSolicitante
    End If


    If cboComprador <> "Todos" Then
       strFiltro = strFiltro & " and COMPRADOR='" & cboComprador & "'"
       strTitulo = strTitulo & "/Gestor " & cboGestor
    End If

    If cboOds <> "Todos" Then
       strFiltro = strFiltro & " and ods=" & cboOds
       strTitulo = strTitulo & "/Ods " & cboOds
    End If

'    If cboUnidade <> "Todos" Then
'       strFiltro = strFiltro & " and unidade='" & cboUnidade & "'"
'       strTitulo = strTitulo & "/Unidade " & cboUnidade
'    End If
    
    '**************************************************************
    'Tratar datas
        strData = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
        strDataInicio = Month(Me.dtpInicio) & "/" & Day(Me.dtpInicio) & "/" & Year(Me.dtpInicio)
        strDataFim = Month(Me.dtpFim) & "/" & Day(Me.dtpFim) & "/" & Year(Me.dtpFim)
        strDataInicioAbertura = Month(Me.dtpInicioAbertura) & "/" & Day(Me.dtpInicioAbertura) & "/" & Year(Me.dtpInicioAbertura)
        strDataFimAbertura = Month(Me.dtpFimAbertura) & "/" & Day(Me.dtpFimAbertura) & "/" & Year(Me.dtpFimAbertura)
        strDataInicioConclusao = Month(Me.dtpInicioConclusao) & "/" & Day(Me.dtpInicioConclusao) & "/" & Year(Me.dtpInicioConclusao)
        strDataFimConclusao = Month(Me.dtpFimConclusao) & "/" & Day(Me.dtpFimConclusao) & "/" & Year(Me.dtpFimConclusao)
    '***********************************************************
    
    If optAtrazados.Value Then
        strFiltro = strFiltro & " and [LIMITE PARA COMPRA] <'" & strData & "'"
        strTitulo = strTitulo & "/Atrasados"
    End If
    
    If optPorPeriodo.Value Then
        strFiltro = strFiltro & " and [LIMITE PARA COMPRA] >='" & strDataInicio & "' AND [LIMITE PARA COMPRA] <='" & strDataFim & "'"
        strTitulo = strTitulo & "/Por periodo de Previsão de Conclusão de " & dtpInicio & " até " & dtpFim
    End If
    
    If optPorPeriodoAbertura.Value Then
        strFiltro = strFiltro & " and [início do processo] >='" & strDataInicioAbertura & "' AND [início do processo] <='" & strDataFimAbertura & "'"
        strTitulo = strTitulo & "/Por periodo de Abertura de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If
    
    If optProPeriodoConclusao.Value Then
        strFiltro = strFiltro & " and [CONCLUSÃO] >='" & strDataInicioConclusao & "' AND [CONCLUSÃO] <='" & strDataFimConclusao & "'"
        strTitulo = strTitulo & "/Por periodo de Conclusão de " & dtpInicioConclusao & " até " & dtpFimConclusao
    End If
    
    strFiltro = strFiltro & " order by PROCESSO"
    
    optOrdem(1).Value = True
    
    Adodc1.RecordSource = strFiltro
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

Private Sub btnImprimir_Click()
On Error GoTo Errado
Dim strOrdem As String

    With rsRelat
        .CursorLocation = adUseClient
        .Open Adodc1.RecordSource, cnn, adOpenStatic, adLockReadOnly
        .Sort = Adodc1.Recordset.Sort
        
        strOrdem = ""
        Select Case .Sort
            Case Is = ""
                strOrdem = "PROCESSO"
            Case Is = "PROCESSO"
                strOrdem = "PROCESSO"
            Case Is = "ODS"
                strOrdem = "ODS"
            Case Is = "[INÍCIO DO PROCESSO]"
                strOrdem = "Início do Processo"
        End Select
        
        Set rptCompras.DataSource = rsRelat
        rptCompras.Sections("section2").Controls("lblTitulo").Caption = Me.Caption & " - Ordenado por " & strOrdem
        rptCompras.Show vbModal, Me
        .Close
    End With

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLimparFiltros_Click()
On Error GoTo Errado
    
    booLimpar = True
    
    Screen.MousePointer = vbHourglass
    
    optTodosPrevTerm.Value = True
    optSituacaoTodas.Value = True
    optTodasConclusao.Value = True
    optTodasAbertura.Value = True
    optOrdem(1).Value = True
    cboSolicitante.Text = "Todos"
    cboComprador.Text = "Todos"
    cboOds = "Todos"
    
    Adodc1.RecordSource = "Select * From Compras WHERE [INÍCIO DO PROCESSO]>'" & Format(DateAdd("yyyy", -4, Date), "mm/dd/yyyy") & "' order by PROCESSO"
    Adodc1.Refresh
    Adodc1.Recordset.MoveLast
    Me.Caption = "COMPRAS"
    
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
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Processo p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "PROCESSO ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Processo " & edProcura.Text
            
            Adodc1.Recordset.MoveFirst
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
        frmComprasVisual.Show vbModal, Me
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

    cTabela = "COMPRAS"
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
On Error GoTo Errado
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        btnVoltaReg.Enabled = True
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
    Adodc1.Recordset.MoveLast
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True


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
    'If VerComando(Me.Name & ".Open", "V", True) Then
    cOperacao = "Visualizar"
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        
        frmComprasVisual.Adodc1.Recordset.Find "PROCESSO = " & Adodc1.Recordset.Fields("PROCESSO"), , , 1
        frmComprasVisual.Show vbModal, Me
    'End If
Exit_btnVisualizar_Click:
    Exit Sub

Err_btnVisualizar_Click:
    MsgBox Err.Description
    Resume Exit_btnVisualizar_Click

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

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo Errado
    Select Case KeyAscii
        Case vbKeyReturn
            btnVisualizar_Click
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

    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    Adodc1.ConnectionString = cStringConnect
    Adodc1.RecordSource = "Select * From Compras WHERE [INÍCIO DO PROCESSO]>'" & Format(DateAdd("yyyy", -4, Date), "mm/dd/yyyy") & "' order by PROCESSO"
    Adodc1.Refresh
    
    If Not Adodc1.Recordset.EOF Then
        Adodc1.Recordset.MoveLast
    End If
    
    cFiltroOriginal = Me.Adodc1.RecordSource
     'Preeche combo SOLICITANTE
    With rsCombo
    rsCombo.Open "select distinct SOLICITANTE as SOLICITANTE from COMPRAS order by SOLICITANTE", cnn, adOpenStatic, adLockReadOnly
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
    
     'Preeche combo COMPRADOR
    With rsCombo
    rsCombo.Open "select distinct COMPRADOR from COMPRAS order by COMPRADOR", cnn, adOpenStatic, adLockReadOnly
    cboComprador.Clear
    Do While Not .EOF
        If Not IsNull(!COMPRADOR) Then
            cboComprador.AddItem !COMPRADOR
        End If
        .MoveNext
    Loop
    .Close
    cboComprador.AddItem "Todos"
    cboComprador.Text = "Todos"
    End With

     'Preeche combo ods
    With rsCombo
    rsCombo.Open "select distinct ods from COMPRAS order by ods", cnn, adOpenStatic, adLockReadOnly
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
    
    Frame5.Height = 495
    dtpInicio.Value = Date
    dtpFim.Value = Date
    
    Frame8.Height = 495
    dtpInicioAbertura.Value = Date
    dtpFimAbertura.Value = Date
    
    Frame11.Height = 495
    dtpInicioConclusao.Value = Date
    dtpFimConclusao.Value = Date
    
    'btnNovoReg.Enabled = Not cUsuarioExterno
    'btnAlterar.Enabled = (Not cUsuarioExterno Or cPlanejamento)

    booLimpar = False


Exit_SemErro:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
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
    End Select
    
    Adodc1.Recordset.MoveLast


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

Private Sub optEmAnda_Click()
On Error GoTo Errado

    btnAplicarFiltro_Click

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

Private Sub cboComprador_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboOds_Click()

    btnAplicarFiltro_Click


End Sub

Private Sub cboSolicitante_Click()

    btnAplicarFiltro_Click

End Sub

