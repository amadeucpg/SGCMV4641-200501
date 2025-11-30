VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmOsLista 
   Caption         =   "Ordem de Serviço - Henry Borden"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14670
   FillColor       =   &H8000000F&
   Icon            =   "OsLista.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   14120.6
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
      Picture         =   "OsLista.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   39
      ToolTipText     =   "Visualizar impressão"
      Top             =   7875
      UseMaskColor    =   -1  'True
      Width           =   495
   End
   Begin VB.CommandButton btnExportarExcel 
      Enabled         =   0   'False
      Height          =   495
      Left            =   8925
      Picture         =   "OsLista.frx":0F34
      Style           =   1  'Graphical
      TabIndex        =   38
      ToolTipText     =   "Exportar para Excel"
      Top             =   7875
      Width           =   495
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "OsLista.frx":1376
      Height          =   5595
      Left            =   60
      TabIndex        =   15
      Top             =   120
      Width           =   14535
      _ExtentX        =   25638
      _ExtentY        =   9869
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
      ColumnCount     =   16
      BeginProperty Column00 
         DataField       =   "AREA EXECUTANTE"
         Caption         =   "AREA EXECUTANTE"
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
         DataField       =   "OS Nº"
         Caption         =   "OS-UHB Nº"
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
      BeginProperty Column03 
         DataField       =   "LOCAL"
         Caption         =   "LOCAL"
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
         DataField       =   "Equipamento"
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
      BeginProperty Column05 
         DataField       =   "DOC"
         Caption         =   "DOC"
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
         DataField       =   "PIEI_1"
         Caption         =   "NUMERO"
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
         DataField       =   "n_ods"
         Caption         =   "ODS Nº"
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
         DataField       =   "PIEI_3"
         Caption         =   "PIEI_3"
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
         DataField       =   "SITUACAO"
         Caption         =   "SITUACAO"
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
         DataField       =   "DESCRICAO"
         Caption         =   "DESCRICAO"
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
         DataField       =   "DISPOSIÇÃO"
         Caption         =   "DISPOSIÇÃO"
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
         DataField       =   "INICIO"
         Caption         =   "INICIO"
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
         DataField       =   "FIM"
         Caption         =   "FIM"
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
         DataField       =   "EXECUTANTE"
         Caption         =   "EXECUTANTE"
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
         DataField       =   "rt"
         Caption         =   "rt"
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
            ColumnWidth     =   3000,145
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1105,799
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   999,857
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2500,216
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   2500,216
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   499,929
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   1196,851
         EndProperty
         BeginProperty Column07 
            Object.Visible         =   -1  'True
            ColumnWidth     =   802,864
         EndProperty
         BeginProperty Column08 
            Object.Visible         =   0   'False
            ColumnWidth     =   999,857
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   1302,792
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   1757,481
         EndProperty
         BeginProperty Column11 
            ColumnWidth     =   1757,481
         EndProperty
         BeginProperty Column12 
            ColumnWidth     =   1757,481
         EndProperty
         BeginProperty Column13 
            ColumnWidth     =   1757,481
         EndProperty
         BeginProperty Column14 
            ColumnWidth     =   1757,481
         EndProperty
         BeginProperty Column15 
            ColumnWidth     =   1757,481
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
      Left            =   12720
      TabIndex        =   35
      Text            =   "Text1"
      Top             =   5760
      Width           =   615
   End
   Begin VB.Timer Timer2 
      Left            =   8040
      Top             =   5520
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   495
      Left            =   5445
      Picture         =   "OsLista.frx":138B
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Pesquisa código"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   495
      Left            =   5955
      Picture         =   "OsLista.frx":14FD
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Visualizar"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   375
      Left            =   12840
      Picture         =   "OsLista.frx":166F
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Altera registro"
      Top             =   7995
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   9930
      Picture         =   "OsLista.frx":1771
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Sai"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnNovoReg 
      Enabled         =   0   'False
      Height          =   495
      Left            =   8430
      Picture         =   "OsLista.frx":1873
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Novo registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   495
      Left            =   6450
      Picture         =   "OsLista.frx":1975
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Primeiro registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   495
      Left            =   6945
      Picture         =   "OsLista.frx":1A77
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Volta um registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   495
      Left            =   7440
      Picture         =   "OsLista.frx":1BE9
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Avança um registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   495
      Left            =   7935
      Picture         =   "OsLista.frx":1D5B
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Último registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   4710
      TabIndex        =   0
      Text            =   "1"
      Top             =   7980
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
      Height          =   1815
      Left            =   45
      TabIndex        =   11
      Top             =   6000
      Width           =   14535
      Begin VB.Frame Frame5 
         Caption         =   "Data de inicio"
         Height          =   855
         Left            =   7665
         TabIndex        =   41
         Top             =   840
         Width           =   2745
         Begin VB.OptionButton optPorPeriodoInicio 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   990
            TabIndex        =   43
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasInicio 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   42
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFimInicio 
            Height          =   255
            Left            =   1380
            TabIndex        =   44
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   52756483
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioInicio 
            Height          =   255
            Left            =   45
            TabIndex        =   45
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   52756483
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame12 
         Caption         =   "Local do Equipamento"
         Height          =   615
         Left            =   120
         TabIndex        =   33
         Top             =   840
         Width           =   4785
         Begin VB.ComboBox cboEquipamento 
            Height          =   315
            ItemData        =   "OsLista.frx":1E5D
            Left            =   120
            List            =   "OsLista.frx":1E5F
            Sorted          =   -1  'True
            TabIndex        =   34
            Text            =   "Todos"
            Top             =   240
            Width           =   4575
         End
      End
      Begin VB.CommandButton btnFiltroAvancado 
         Caption         =   "Filtro avançado"
         Height          =   315
         Left            =   13200
         TabIndex        =   32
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
         TabIndex        =   31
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
         TabIndex        =   30
         Top             =   240
         UseMaskColor    =   -1  'True
         Width           =   1215
      End
      Begin VB.Frame Frame11 
         Caption         =   "Data Fim"
         Height          =   855
         Left            =   10410
         TabIndex        =   25
         Top             =   840
         Width           =   2745
         Begin VB.OptionButton optTodasConclusao 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   27
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optProPeriodoConclusao 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   990
            TabIndex        =   26
            Top             =   170
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtpFimConclusao 
            Height          =   255
            Left            =   1380
            TabIndex        =   28
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   52756483
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioConclusao 
            Height          =   255
            Left            =   45
            TabIndex        =   29
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   52756483
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Data de abertura"
         Height          =   855
         Left            =   4920
         TabIndex        =   20
         Top             =   840
         Width           =   2745
         Begin VB.OptionButton optPorPeriodoAbertura 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   960
            TabIndex        =   24
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasAbertura 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   21
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFimAbertura 
            Height          =   255
            Left            =   1380
            TabIndex        =   22
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   52756483
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioAbertura 
            Height          =   255
            Left            =   45
            TabIndex        =   23
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yyyy"
            Format          =   52756483
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Executante"
         Height          =   615
         Left            =   8520
         TabIndex        =   18
         Top             =   240
         Width           =   4575
         Begin VB.ComboBox cboResponsavel 
            Height          =   315
            ItemData        =   "OsLista.frx":1E61
            Left            =   120
            List            =   "OsLista.frx":1E63
            Sorted          =   -1  'True
            TabIndex        =   19
            Text            =   "Todos"
            Top             =   240
            Width           =   4335
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Area Executante"
         Height          =   615
         Left            =   3990
         TabIndex        =   16
         Top             =   240
         Width           =   4455
         Begin VB.ComboBox cboAreaExecutante 
            Height          =   315
            ItemData        =   "OsLista.frx":1E65
            Left            =   120
            List            =   "OsLista.frx":1E67
            Sorted          =   -1  'True
            TabIndex        =   17
            Text            =   "Todos"
            Top             =   240
            Width           =   4215
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Situação"
         Height          =   495
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   3735
         Begin VB.OptionButton optConcluidasAnalise 
            Caption         =   "Concluídas"
            Height          =   195
            Left            =   2400
            TabIndex        =   40
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optSituacaoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   150
            TabIndex        =   14
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optEmAnda 
            Caption         =   "Pendente"
            Height          =   195
            Left            =   1100
            TabIndex        =   13
            Top             =   240
            Width           =   1095
         End
      End
   End
   Begin VB.Label Label4 
      Caption         =   "OS's"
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
      Left            =   13440
      TabIndex        =   37
      Top             =   5760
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
      Left            =   12120
      TabIndex        =   36
      Top             =   5760
      Width           =   525
   End
   Begin VB.Label Label1 
      Caption         =   "OS"
      Height          =   255
      Left            =   4245
      TabIndex        =   10
      Top             =   7995
      Width           =   375
   End
End
Attribute VB_Name = "frmOsLista"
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
    Exit Sub

Err_Sub:

    Screen.MousePointer = vbDefault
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
    Dim strDataInicioInicio As String
    Dim strDataFimInicio As String
    Dim strSituacao As String

    Timer2.Interval = 0
    Me.Caption = "Ordem de Serviço - Henry Borden"
    strTitulo = ""
    strFiltro = ""
    fomFiltro = "where [OS Nº] <> 0"
    
    If optEmAnda.Value Then
        strSituacao = "PENDENTE"
        strFiltro = strFiltro & " and situacao='" & strSituacao & "'"
        strTitulo = "/Pendente"
    End If
    If optConcluidasAnalise.Value Then
        strSituacao = "CONCLUIDO"
        strFiltro = strFiltro & " and situacao='" & strSituacao & "'"
        strTitulo = strTitulo & "/Concluidas"
    End If
    

    If cboResponsavel <> "Todos" Then
        strFiltro = strFiltro & " and EXECUTANTE='" & cboResponsavel & "'"
        strTitulo = strTitulo & "/EXECUTANTE " & cboResponsavel
    End If

    If cboAreaExecutante <> "Todos" Then
        strFiltro = strFiltro & " and [AREA EXECUTANTE]='" & cboAreaExecutante & "'"
        strTitulo = strTitulo & "/Area Executante " & cboAreaExecutante
    End If

    If cboEquipamento <> "Todos" Then
       strFiltro = strFiltro & " and LOCAL='" & cboEquipamento & "'"
       strTitulo = strTitulo & "/Local do Equipamento " & cboEquipamento
    End If

    '**************************************************************
    'Tratar datas para adequar ao padrão do sql server
        strData = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
        strDataInicioAbertura = Month(Me.dtpInicioAbertura) & "/" & Day(Me.dtpInicioAbertura) & "/" & Year(Me.dtpInicioAbertura)
        strDataFimAbertura = Month(Me.dtpFimAbertura) & "/" & Day(Me.dtpFimAbertura) & "/" & Year(Me.dtpFimAbertura)
        strDataInicioConclusao = Month(Me.dtpInicioConclusao) & "/" & Day(Me.dtpInicioConclusao) & "/" & Year(Me.dtpInicioConclusao)
        strDataFimConclusao = Month(Me.dtpFimConclusao) & "/" & Day(Me.dtpFimConclusao) & "/" & Year(Me.dtpFimConclusao)
        strDataInicioInicio = Month(Me.dtpInicioInicio) & "/" & Day(Me.dtpInicioInicio) & "/" & Year(Me.dtpInicioInicio)
        strDataFimInicio = Month(Me.dtpFimInicio) & "/" & Day(Me.dtpFimInicio) & "/" & Year(Me.dtpFimInicio)
    '***********************************************************

    If optPorPeriodoAbertura.Value Then
        strFiltro = strFiltro & " and data >='" & strDataInicioAbertura & "' AND data <='" & strDataFimAbertura & "'"
        strTitulo = strTitulo & "/Por periodo de Abertura de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If
    
    If optPorPeriodoInicio.Value Then
        strFiltro = strFiltro & " and inicio >='" & strDataInicioInicio & "' AND inicio <='" & strDataFimInicio & "'"
        strTitulo = strTitulo & "/Por periodo de Inicio de " & dtpInicioInicio & " até " & dtpFimInicio
    End If

    If optProPeriodoConclusao.Value Then
        strFiltro = strFiltro & " and FIM >='" & strDataInicioConclusao & "' AND FIM <='" & strDataFimConclusao & "'"
        strTitulo = strTitulo & "/Por periodo de Conclusão de " & dtpInicioConclusao & " até " & dtpFimConclusao
    End If
   
    
    fomFiltro = fomFiltro & strFiltro
    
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
    
    
    Set rptRelatorioOs.DataSource = rsRelat
      
    rptRelatorioOs.Sections("section2").Controls("lblTitulo").Caption = Me.Caption & " - Ordenado por " & strOrdem
    
    rptRelatorioOs.Show vbModal
    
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
    cboResponsavel.Text = "Todos"
    cboAreaExecutante.Text = "Todos"
    cboEquipamento = "Todos"
    
    fomFiltro = "where [OS Nº] <> 0"
    
    With rstFom
        If .State = adStateOpen Then .Close
        .Open fomCampos & fomTabela & fomFiltro & fomOrdem, cnnFom, adOpenStatic, adLockReadOnly
        Set DataGrid1.DataSource = rstFom
        .MoveLast
        Me.Caption = "Ordem de Serviço - Henry Borden"
        Text1.Text = .RecordCount
    End With
    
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
    
    If edProcura.Text <> "" Then
        If IsNull(edProcura) Then
            MsgBox "Desculpe-me, mas você não digitou o número da FOM p/ eu procurar"
            edProcura.SetFocus
        Else
            cPesq = edProcura.Text
            rstFom.Find "[OS Nº] ='" & cPesq & "'", , , 1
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
    intNumeroFom = rstFom![OS Nº]
    frmOsVisual.Show vbModal, Me
    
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
    .Open "select distinct LOCAL " & fomTabela & fomFiltro & "order by LOCAL", cnnFom, adOpenStatic, adLockReadOnly
    cboEquipamento.Clear
    Do While Not .EOF
        If Not IsNull(!LOCAL) Then
            cboEquipamento.AddItem !LOCAL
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

Private Sub cboAreaExecutante_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboAreaExecutante_DropDown()
On Error GoTo Errado

    Set rsCombo = New ADODB.Recordset
    With rsCombo
      'Preeche combo origem
    .Open "select distinct [AREA EXECUTANTE] " & fomTabela & fomFiltro & "order by [AREA EXECUTANTE]", cnnFom, adOpenStatic, adLockReadOnly
    cboAreaExecutante.Clear
    Do While Not .EOF
        If Not IsNull(![AREA EXECUTANTE]) Then
            cboAreaExecutante.AddItem ![AREA EXECUTANTE]
        End If
        .MoveNext
    Loop
    .Close
    cboAreaExecutante.AddItem "Todos"
    cboAreaExecutante = "Todos"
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
    .Open "select distinct EXECUTANTE " & fomTabela & fomFiltro & "order by EXECUTANTE", cnnFom, adOpenStatic, adLockReadOnly
    cboResponsavel.Clear
    Do While Not .EOF
        If Not IsNull(!EXECUTANTE) Then
            cboResponsavel.AddItem !EXECUTANTE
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
    edProcura.Text = DataGrid1.Columns(1)
    cODS = DataGrid1.Columns(1)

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

    'abrir recordset fom's
'    fomCampos = "SELECT VW_OS_ASP.*,TAB_VW_TRANSFERENCIA.descr_piei_1,TAB_VW_TRANSFERENCIA.descr_piei_2,TAB_VW_TRANSFERENCIA.descr_piei_3 "
'    fomTabela = "FROM VW_OS_ASP INNER JOIN TAB_VW_TRANSFERENCIA ON VW_OS_ASP.n_fom = TAB_VW_TRANSFERENCIA.n_fom "
'    fomFiltro = "where VW_OS_ASP.n_fom <> 0"
'    fomOrdem = " order by VW_OS_ASP.n_fom"
    fomCampos = "SELECT * "
    fomTabela = "FROM VW_OS_VB "
    fomFiltro = "where [OS Nº] <> 0"
    fomOrdem = " order by [OS Nº]"
    
    Set rstFom = New ADODB.Recordset
    
    With rstFom
        .CursorLocation = adUseClient
        .Open fomCampos & fomTabela & fomFiltro & fomOrdem, cnnFom, adOpenStatic, adLockReadOnly
        .MoveLast
        Text1.Text = .RecordCount
        edProcura.Text = ![OS Nº]
        cFiltroOriginal = .Source
    End With
   
    Set DataGrid1.DataSource = rstFom

    Frame8.Height = 495
    dtpInicioAbertura.Value = Date
    dtpFimAbertura.Value = Date
    
    Frame5.Height = 495
    dtpInicioInicio.Value = Date
    dtpFimInicio.Value = Date
    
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

Private Sub optPorPeriodoInicio_Click()
On Error GoTo Errado

    Timer2.Interval = 500
    'dimensiona frame quando seleciona por periodo
    If optPorPeriodoInicio.Value = True Then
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

Private Sub optTodasInicio_Click()
On Error GoTo Errado

    If Frame5.Height = 855 Then
        Frame5.Height = 495
    End If
    
    Timer2.Interval = 0
    
    If Not booLimpar Then btnAplicarFiltro_Click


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
