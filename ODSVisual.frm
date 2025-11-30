VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmOdsVisual 
   Caption         =   "ODS"
   ClientHeight    =   7875
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   12645
   ControlBox      =   0   'False
   Icon            =   "ODSVisual.frx":0000
   KeyPreview      =   -1  'True
   ScaleHeight     =   8317.048
   ScaleMode       =   0  'User
   ScaleWidth      =   12772.72
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtTurmasEnvolvidas 
      DataField       =   "TURMASENVOLVIDAS"
      DataSource      =   "Adodc1"
      Height          =   285
      Left            =   0
      Locked          =   -1  'True
      TabIndex        =   159
      Text            =   "Turmas"
      Top             =   7320
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Atualizar informações FOM/OS - UHB"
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
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   158
      Top             =   7320
      Width           =   2295
   End
   Begin VB.ComboBox cboRTUtilizada 
      DataField       =   "RT"
      DataSource      =   "Adodc1"
      Height          =   315
      ItemData        =   "ODSVisual.frx":1CCA
      Left            =   6960
      List            =   "ODSVisual.frx":1CCC
      Sorted          =   -1  'True
      TabIndex        =   155
      Text            =   "RT"
      ToolTipText     =   "rt"
      Top             =   7680
      Visible         =   0   'False
      Width           =   5535
   End
   Begin VB.TextBox txtFom 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "NFOM"
      DataSource      =   "Adodc1"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   9960
      TabIndex        =   148
      Top             =   -23
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "ODS"
      DataSource      =   "Adodc1"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1200
      TabIndex        =   144
      TabStop         =   0   'False
      Text            =   "ODS"
      Top             =   -23
      Width           =   1695
   End
   Begin VB.CommandButton btnOk 
      Height          =   495
      Left            =   5400
      Picture         =   "ODSVisual.frx":1CCE
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Sai salvando"
      Top             =   7320
      Width           =   495
   End
   Begin VB.CommandButton btnAlterarOds 
      Height          =   495
      Left            =   5280
      Picture         =   "ODSVisual.frx":1DD0
      Style           =   1  'Graphical
      TabIndex        =   143
      ToolTipText     =   "Altera registro"
      Top             =   7320
      Width           =   495
   End
   Begin VB.TextBox Text1 
      DataField       =   "USERS"
      DataSource      =   "Adodc1"
      Height          =   300
      Left            =   0
      Locked          =   -1  'True
      TabIndex        =   137
      Top             =   7680
      Visible         =   0   'False
      Width           =   1755
   End
   Begin VB.TextBox txtTurmasPendentes 
      DataField       =   "TURMASPENDENTES"
      DataSource      =   "Adodc1"
      Height          =   285
      Left            =   2400
      TabIndex        =   136
      Top             =   7320
      Visible         =   0   'False
      Width           =   2775
   End
   Begin MSAdodcLib.Adodc adodcPlanejamento 
      Height          =   375
      Left            =   8400
      Top             =   7200
      Visible         =   0   'False
      Width           =   1920
      _ExtentX        =   3387
      _ExtentY        =   661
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
      Caption         =   "Adodc5"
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
   Begin MSAdodcLib.Adodc AdodcF3 
      Height          =   330
      Left            =   10560
      Top             =   7080
      Visible         =   0   'False
      Width           =   1995
      _ExtentX        =   3519
      _ExtentY        =   582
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
      Caption         =   "AdodcF3"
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
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   11940
      Picture         =   "ODSVisual.frx":1ED2
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Último registro"
      Top             =   7560
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   11565
      Picture         =   "ODSVisual.frx":1FD4
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Avança registro"
      Top             =   7560
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   10080
      Picture         =   "ODSVisual.frx":2146
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Volta um registro"
      Top             =   7320
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   10815
      Picture         =   "ODSVisual.frx":22B8
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Primeiro registro"
      Top             =   7560
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   8520
      Picture         =   "ODSVisual.frx":23BA
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   7440
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   6000
      Picture         =   "ODSVisual.frx":252C
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Cancela"
      Top             =   7320
      Width           =   495
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   12315
      Picture         =   "ODSVisual.frx":262E
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Ajuda"
      Top             =   7560
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   7800
      TabIndex        =   24
      Text            =   "1"
      Top             =   7440
      Width           =   735
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   6360
      Top             =   7200
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   582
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
   Begin TabDlg.SSTab SSTab1 
      Height          =   6735
      Left            =   0
      TabIndex        =   27
      Top             =   480
      Width           =   12600
      _ExtentX        =   22225
      _ExtentY        =   11880
      _Version        =   393216
      Tabs            =   7
      TabsPerRow      =   7
      TabHeight       =   706
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "ODS"
      TabPicture(0)   =   "ODSVisual.frx":27A0
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameODS"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Informações"
      TabPicture(1)   =   "ODSVisual.frx":27BC
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameDiario"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Atividades"
      TabPicture(2)   =   "ODSVisual.frx":27D8
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FramePlanejamento"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Anexos"
      TabPicture(3)   =   "ODSVisual.frx":27F4
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "FrameDocumentos"
      Tab(3).ControlCount=   1
      TabCaption(4)   =   "Sub-ODS's"
      TabPicture(4)   =   "ODSVisual.frx":2810
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "DataGrid4"
      Tab(4).Control(1)=   "adodcSubOds"
      Tab(4).Control(2)=   "Frame13"
      Tab(4).ControlCount=   3
      TabCaption(5)   =   "Contratos/Compras"
      TabPicture(5)   =   "ODSVisual.frx":282C
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "FrameCompras"
      Tab(5).ControlCount=   1
      TabCaption(6)   =   "Histórico"
      TabPicture(6)   =   "ODSVisual.frx":2848
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "FrameContratos"
      Tab(6).ControlCount=   1
      Begin VB.Frame Frame13 
         Caption         =   "Detalhe da ODS selecionada"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1455
         Left            =   -74880
         TabIndex        =   164
         Top             =   5040
         Width           =   12255
         Begin VB.TextBox Text9 
            DataField       =   "FECHA"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "d/M/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataSource      =   "adodcSubOds"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   10200
            Locked          =   -1  'True
            TabIndex        =   170
            ToolTipText     =   "Conclusão"
            Top             =   480
            Width           =   1695
         End
         Begin VB.TextBox Text8 
            DataField       =   "PFECH"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "d/M/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataSource      =   "adodcSubOds"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   8415
            Locked          =   -1  'True
            TabIndex        =   169
            ToolTipText     =   "Previsão de término"
            Top             =   480
            Width           =   1575
         End
         Begin VB.TextBox txtClassificacao 
            DataField       =   "MANUTENÇÃO"
            DataSource      =   "adodcSubOds"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   10200
            Locked          =   -1  'True
            TabIndex        =   168
            Top             =   1080
            Width           =   1935
         End
         Begin VB.TextBox txtPrioridade 
            DataField       =   "PRIORIDADE"
            DataSource      =   "adodcSubOds"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   8400
            Locked          =   -1  'True
            TabIndex        =   167
            Top             =   1080
            Width           =   1575
         End
         Begin VB.TextBox Text5 
            DataField       =   "RELATÓRIO"
            DataSource      =   "adodcSubOds"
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
            Left            =   1080
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   166
            Top             =   885
            Width           =   7095
         End
         Begin VB.TextBox Text2 
            DataField       =   "DESC1"
            DataSource      =   "adodcSubOds"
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
            Left            =   1080
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   165
            Top             =   240
            Width           =   7095
         End
         Begin VB.Label Label2 
            Caption         =   "Descrição"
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
            Left            =   150
            TabIndex        =   176
            Top             =   390
            Width           =   885
         End
         Begin VB.Label LabelODS 
            Caption         =   "Prioridade"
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
            Index           =   30
            Left            =   8400
            TabIndex        =   175
            Top             =   840
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Classificação"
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
            Index           =   29
            Left            =   10200
            TabIndex        =   174
            Top             =   840
            Width           =   1335
         End
         Begin VB.Label LabelODS 
            Caption         =   "Conclusão"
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
            Index           =   28
            Left            =   10200
            TabIndex        =   173
            Top             =   240
            Width           =   1575
         End
         Begin VB.Label LabelODS 
            Caption         =   "Prev. Término"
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
            Index           =   27
            Left            =   8415
            TabIndex        =   172
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label LabelODS 
            Caption         =   "Relatório"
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
            Index           =   26
            Left            =   150
            TabIndex        =   171
            Top             =   1005
            Width           =   855
         End
      End
      Begin MSAdodcLib.Adodc adodcSubOds 
         Height          =   375
         Left            =   -74760
         Top             =   6120
         Visible         =   0   'False
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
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
         Caption         =   "subods"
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
      Begin VB.Frame FrameDocumentos 
         BorderStyle     =   0  'None
         Height          =   5655
         Left            =   -74880
         TabIndex        =   114
         Top             =   453
         Width           =   11700
         Begin VB.CommandButton btnAbrirDoc 
            Caption         =   "Visualizar Documento"
            Height          =   495
            Left            =   5453
            Picture         =   "ODSVisual.frx":2864
            TabIndex        =   117
            ToolTipText     =   "Abre documento"
            Top             =   5160
            Width           =   1095
         End
         Begin VB.CommandButton btnExcluir 
            Caption         =   "Excluir Documento"
            Height          =   495
            Left            =   6593
            Picture         =   "ODSVisual.frx":312E
            TabIndex        =   116
            ToolTipText     =   "Exclui registro"
            Top             =   5160
            Width           =   1095
         End
         Begin VB.CommandButton btnAnexar 
            Caption         =   "Anexar Documento"
            Height          =   495
            Left            =   4313
            TabIndex        =   115
            Top             =   5160
            Width           =   1095
         End
         Begin MSComDlg.CommonDialog dialogoAnexarDoc 
            Left            =   360
            Top             =   5280
            _ExtentX        =   847
            _ExtentY        =   847
            _Version        =   393216
            CancelError     =   -1  'True
            DialogTitle     =   "Anexar Documento à ODS"
            Filter          =   "Todos os tipos de arquivos"
            MaxFileSize     =   1000
         End
         Begin MSDataGridLib.DataGrid DataGrid2 
            Bindings        =   "ODSVisual.frx":32A0
            Height          =   5055
            Left            =   30
            TabIndex        =   118
            Top             =   0
            Width           =   11655
            _ExtentX        =   20558
            _ExtentY        =   8916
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
            ColumnCount     =   7
            BeginProperty Column00 
               DataField       =   "tipoanexo"
               Caption         =   "Tipo de documento"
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
               DataField       =   "nomenovo"
               Caption         =   "Nome do documento"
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
               DataField       =   "caminhonovo"
               Caption         =   "Caminho do arquivo"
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
               DataField       =   "caminhooriginal"
               Caption         =   "Caminho original do arquivo"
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
               DataField       =   "extensao"
               Caption         =   "extensao"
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
               DataField       =   "id"
               Caption         =   "id"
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
               DataField       =   "ods"
               Caption         =   "ods"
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
                  Object.Visible         =   0   'False
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   6300,284
               EndProperty
               BeginProperty Column02 
                  Object.Visible         =   0   'False
                  ColumnWidth     =   4995,213
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   4995,213
               EndProperty
               BeginProperty Column04 
                  Object.Visible         =   0   'False
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column05 
                  Object.Visible         =   0   'False
                  ColumnWidth     =   915,024
               EndProperty
               BeginProperty Column06 
                  Object.Visible         =   0   'False
                  ColumnWidth     =   915,024
               EndProperty
            EndProperty
         End
         Begin MSAdodcLib.Adodc Adodc8 
            Height          =   330
            Left            =   8010
            Top             =   5400
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   582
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
            Caption         =   "Adodc8"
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
      End
      Begin VB.Frame FrameCompras 
         BorderStyle     =   0  'None
         Height          =   5655
         Left            =   -74880
         TabIndex        =   113
         Top             =   453
         Width           =   12375
         Begin MSDataGridLib.DataGrid dgContratos 
            Bindings        =   "ODSVisual.frx":32B5
            Height          =   4815
            Left            =   0
            TabIndex        =   177
            Top             =   0
            Width           =   11655
            _ExtentX        =   20558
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
            ColumnCount     =   6
            BeginProperty Column00 
               DataField       =   "PROCESSO"
               Caption         =   "PROCESSO"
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
            BeginProperty Column02 
               DataField       =   "MODALIDADE"
               Caption         =   "MODALIDADE"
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
               DataField       =   "INÍCIO DO PROCESSO"
               Caption         =   "INÍCIO DO PROCESSO"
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
               DataField       =   "VALOR"
               Caption         =   "VALOR"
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
            BeginProperty Column05 
               DataField       =   "OBJETO"
               Caption         =   "OBJETO"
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
                  ColumnWidth     =   1005,165
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column04 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column05 
                  ColumnWidth     =   3344,882
               EndProperty
            EndProperty
         End
         Begin MSAdodcLib.Adodc Adodc4 
            Height          =   330
            Left            =   9360
            Top             =   5280
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   582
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
            Caption         =   "Adodc4"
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
         Begin VB.Label lblValorContratos 
            Caption         =   "Valor"
            Height          =   255
            Left            =   3480
            TabIndex        =   180
            Top             =   5400
            Width           =   2895
         End
         Begin VB.Label lblTotContratos 
            Caption         =   "Total:"
            Height          =   255
            Left            =   0
            TabIndex        =   179
            Top             =   5400
            Width           =   2175
         End
         Begin VB.Label lblContratosMens 
            Caption         =   "Dê um clique duplo sobre o ítem p/ mover-se para a tab. Contratos"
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
            Height          =   255
            Left            =   0
            TabIndex        =   178
            Top             =   4920
            Width           =   7695
         End
      End
      Begin VB.Frame FrameContratos 
         BorderStyle     =   0  'None
         Height          =   5655
         Left            =   -74880
         TabIndex        =   112
         Top             =   453
         Width           =   11655
      End
      Begin VB.Frame FrameODS 
         BorderStyle     =   0  'None
         Caption         =   "Emitir Ordem de Execução de Serviço"
         Height          =   6015
         Left            =   120
         TabIndex        =   86
         Top             =   480
         Width           =   12375
         Begin VB.TextBox Text4 
            DataField       =   "ODI"
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   3360
            TabIndex        =   181
            ToolTipText     =   "Pedido"
            Top             =   225
            Width           =   1095
         End
         Begin VB.TextBox txtODSPrincipal 
            DataField       =   "ODS_Principal"
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   -15
            TabIndex        =   161
            ToolTipText     =   "Pedido"
            Top             =   240
            Width           =   1215
         End
         Begin VB.CheckBox chkAguardando 
            Caption         =   "Aguardando Relatório"
            DataField       =   "AguardeRelatorio"
            DataSource      =   "Adodc1"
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
            Left            =   10560
            TabIndex        =   157
            Top             =   2160
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.TextBox txtRtUtilizada 
            DataField       =   "RT"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7080
            Locked          =   -1  'True
            TabIndex        =   156
            Text            =   "rt"
            Top             =   4080
            Width           =   4815
         End
         Begin VB.CommandButton btnF3RTUtilizada 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   11880
            Style           =   1  'Graphical
            TabIndex        =   154
            ToolTipText     =   "Chama tabela"
            Top             =   4065
            Width           =   375
         End
         Begin VB.ComboBox cboImpactante 
            DataField       =   "IMPACTANTE"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "ODSVisual.frx":32CA
            Left            =   11280
            List            =   "ODSVisual.frx":32D4
            TabIndex        =   152
            Text            =   "impactante"
            ToolTipText     =   "impactante ou não"
            Top             =   3465
            Width           =   975
         End
         Begin VB.ComboBox cboExecutante 
            DataField       =   "EXECUTANTE"
            DataSource      =   "Adodc1"
            Height          =   315
            IntegralHeight  =   0   'False
            ItemData        =   "ODSVisual.frx":32E2
            Left            =   7080
            List            =   "ODSVisual.frx":32E4
            Sorted          =   -1  'True
            TabIndex        =   149
            Text            =   "executante"
            ToolTipText     =   "executante"
            Top             =   3465
            Width           =   4020
         End
         Begin VB.Frame frmPlanejamento 
            Caption         =   "Planejamento"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1455
            Left            =   0
            TabIndex        =   126
            Top             =   4440
            Visible         =   0   'False
            Width           =   12255
            Begin VB.CommandButton btnPlanejamento 
               Caption         =   "Excluir"
               Enabled         =   0   'False
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   2
               Left            =   9000
               TabIndex        =   134
               Top             =   990
               Width           =   1215
            End
            Begin VB.CommandButton btnPlanejamento 
               Caption         =   "Acrescentar"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   1
               Left            =   9000
               TabIndex        =   133
               Top             =   615
               Width           =   1215
            End
            Begin VB.CommandButton btnPlanejamento 
               Caption         =   "Editar"
               Enabled         =   0   'False
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   0
               Left            =   9000
               TabIndex        =   132
               Top             =   240
               Width           =   1215
            End
            Begin MSDataGridLib.DataGrid DataGrid3 
               Bindings        =   "ODSVisual.frx":32E6
               Height          =   1095
               Left            =   120
               TabIndex        =   131
               Top             =   240
               Width           =   8775
               _ExtentX        =   15478
               _ExtentY        =   1931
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
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   10
               BeginProperty Column00 
                  DataField       =   "ID"
                  Caption         =   "ID"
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
                  DataField       =   "numODS"
                  Caption         =   "numODS"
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
                  DataField       =   "Data"
                  Caption         =   "Data"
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
                  DataField       =   "Turma"
                  Caption         =   "Turma"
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
                  DataField       =   "Prev_Termino"
                  Caption         =   "Prev_Termino"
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
                  DataField       =   "Data_Conclusao"
                  Caption         =   "Data_Conclusao"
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
                  DataField       =   "HH_Planejado"
                  Caption         =   "HH_Planejado"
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
                  DataField       =   "HH_Utilizado"
                  Caption         =   "HH_Utilizado"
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
                  DataField       =   "IndisponivelTurma"
                  Caption         =   "Indisp."
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   5
                     Format          =   ""
                     HaveTrueFalseNull=   1
                     TrueValue       =   "X"
                     FalseValue      =   ""
                     NullValue       =   "Nulo"
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   7
                  EndProperty
               EndProperty
               BeginProperty Column09 
                  DataField       =   "ObsevaçãoPlan"
                  Caption         =   "ObsevaçãoPlan"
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
                     Object.Visible         =   0   'False
                     ColumnWidth     =   1305,071
                  EndProperty
                  BeginProperty Column01 
                     Object.Visible         =   0   'False
                     ColumnWidth     =   915,024
                  EndProperty
                  BeginProperty Column02 
                     ColumnWidth     =   945,071
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   1739,906
                  EndProperty
                  BeginProperty Column04 
                     ColumnWidth     =   1200,189
                  EndProperty
                  BeginProperty Column05 
                     ColumnWidth     =   1200,189
                  EndProperty
                  BeginProperty Column06 
                     ColumnWidth     =   1305,071
                  EndProperty
                  BeginProperty Column07 
                     ColumnWidth     =   1200,189
                  EndProperty
                  BeginProperty Column08 
                     Alignment       =   2
                     ColumnWidth     =   794,835
                  EndProperty
                  BeginProperty Column09 
                     Object.Visible         =   0   'False
                     ColumnWidth     =   1739,906
                  EndProperty
               EndProperty
            End
            Begin VB.TextBox txtPrevisaoHH 
               DataField       =   "HHPREVISAO"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   11295
               TabIndex        =   128
               ToolTipText     =   "Pedido"
               Top             =   210
               Width           =   855
            End
            Begin VB.TextBox txtHHUtilizadas 
               DataField       =   "HHREAL"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   11280
               TabIndex        =   127
               ToolTipText     =   "Pedido"
               Top             =   660
               Width           =   855
            End
            Begin VB.Label LabelODS 
               Caption         =   "Previsão H.H."
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   4
               Left            =   10320
               TabIndex        =   130
               Top             =   180
               Width           =   855
            End
            Begin VB.Label LabelODS 
               Caption         =   "H.H. Utilizadas"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   12
               Left            =   10320
               TabIndex        =   129
               Top             =   630
               Width           =   855
            End
         End
         Begin VB.TextBox edDescEquipamento 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000F&
            DataField       =   "EQUIPAMENTO"
            DataSource      =   "Adodc1"
            Height          =   555
            Left            =   3585
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            TabIndex        =   122
            TabStop         =   0   'False
            Tag             =   "1"
            ToolTipText     =   "Descrição do Equipamento"
            Top             =   1425
            Width           =   6735
         End
         Begin VB.CommandButton btnF3CodEquipo 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   3210
            Style           =   1  'Graphical
            TabIndex        =   121
            ToolTipText     =   "Chama tabela"
            Top             =   1425
            Width           =   375
         End
         Begin VB.TextBox txtUnidade 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000F&
            DataField       =   "UNIDADE"
            DataSource      =   "Adodc1"
            Height          =   315
            Left            =   0
            Locked          =   -1  'True
            TabIndex        =   120
            Tag             =   "1"
            Top             =   1425
            Width           =   885
         End
         Begin VB.TextBox txtCodEquipamento 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000F&
            DataField       =   "COD_EQUIP"
            DataSource      =   "Adodc1"
            Height          =   315
            Left            =   885
            Locked          =   -1  'True
            TabIndex        =   119
            Tag             =   "1"
            Top             =   1425
            Width           =   2325
         End
         Begin VB.CheckBox chkCancelada 
            Caption         =   "Cancelada"
            DataField       =   "destaque"
            DataSource      =   "Adodc1"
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
            Left            =   10680
            TabIndex        =   110
            Top             =   840
            Width           =   1575
         End
         Begin VB.CommandButton btnOrdemServico 
            Caption         =   "Imprimir Ordem de Execução de Serviço"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   660
            Left            =   10560
            TabIndex        =   108
            Top             =   1380
            Width           =   1695
         End
         Begin VB.CommandButton btnEnviarGuia 
            Caption         =   "Enviar Guia de Entrega On-Line"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   11040
            TabIndex        =   107
            Top             =   5640
            Visible         =   0   'False
            Width           =   1695
         End
         Begin MSComCtl2.MonthView Calendar1 
            Height          =   2370
            Left            =   2640
            TabIndex        =   106
            Top             =   2040
            Visible         =   0   'False
            Width           =   2490
            _ExtentX        =   4392
            _ExtentY        =   4180
            _Version        =   393216
            ForeColor       =   -2147483630
            BackColor       =   -2147483633
            Appearance      =   1
            StartOfWeek     =   156041217
            CurrentDate     =   39898
         End
         Begin VB.CommandButton btnVerAlt 
            Caption         =   "Ver alterações de datas"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   10800
            TabIndex        =   105
            Top             =   120
            Width           =   1395
         End
         Begin VB.ComboBox cmbInformacao 
            DataField       =   "INFORMAÇÃO"
            DataSource      =   "Adodc1"
            Height          =   315
            IntegralHeight  =   0   'False
            ItemData        =   "ODSVisual.frx":3306
            Left            =   6855
            List            =   "ODSVisual.frx":3308
            Sorted          =   -1  'True
            TabIndex        =   14
            ToolTipText     =   "Informação"
            Top             =   780
            Width           =   3540
         End
         Begin VB.ComboBox cmbEstrutura 
            DataField       =   "USINA"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "ODSVisual.frx":330A
            Left            =   15
            List            =   "ODSVisual.frx":330C
            Sorted          =   -1  'True
            TabIndex        =   10
            Tag             =   "1"
            Text            =   "UTP"
            ToolTipText     =   "Estrutura"
            Top             =   780
            Width           =   1005
         End
         Begin VB.ComboBox cmbClienteEMAE 
            DataField       =   "PEDS"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "ODSVisual.frx":330E
            Left            =   1560
            List            =   "ODSVisual.frx":3318
            Sorted          =   -1  'True
            TabIndex        =   2
            Tag             =   "1"
            Text            =   "cmbClienteEMAE"
            ToolTipText     =   "Cliente EMAE"
            Top             =   780
            Width           =   1005
         End
         Begin VB.ComboBox cmbTitular 
            DataField       =   "ARQUIVO"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "ODSVisual.frx":3324
            Left            =   1335
            List            =   "ODSVisual.frx":3379
            Sorted          =   -1  'True
            TabIndex        =   1
            Tag             =   "1"
            Text            =   "cmbTitular"
            ToolTipText     =   "Titular"
            Top             =   225
            Width           =   1965
         End
         Begin VB.CommandButton btnF3Estrutura 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   1050
            Style           =   1  'Graphical
            TabIndex        =   11
            ToolTipText     =   "Chama tabela"
            Top             =   780
            Width           =   375
         End
         Begin VB.CommandButton btnF3ClienteEMAE 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   2475
            Style           =   1  'Graphical
            TabIndex        =   3
            ToolTipText     =   "Chama tabela"
            Top             =   780
            Width           =   375
         End
         Begin VB.TextBox Desc_Servico 
            DataField       =   "DESC1"
            DataSource      =   "Adodc1"
            Height          =   945
            Left            =   -15
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   15
            Tag             =   "1"
            ToolTipText     =   "Descrição do Serviço"
            Top             =   2280
            Width           =   6705
         End
         Begin VB.TextBox Situacao 
            DataField       =   "SITUAÇÃO"
            DataSource      =   "Adodc1"
            Height          =   945
            Left            =   7050
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   16
            Top             =   2280
            Width           =   5175
         End
         Begin VB.ComboBox Prioridade 
            DataField       =   "PRIORIDADE"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "ODSVisual.frx":349A
            Left            =   4905
            List            =   "ODSVisual.frx":34A4
            Sorted          =   -1  'True
            TabIndex        =   13
            Text            =   "Prioridade"
            ToolTipText     =   "Prioridade"
            Top             =   795
            Width           =   1815
         End
         Begin VB.ComboBox Classificacao 
            DataField       =   "MANUTENÇÃO"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "ODSVisual.frx":34C1
            Left            =   3000
            List            =   "ODSVisual.frx":34D4
            Sorted          =   -1  'True
            TabIndex        =   12
            Text            =   "Classificacao"
            ToolTipText     =   "Classificação"
            Top             =   795
            Width           =   1815
         End
         Begin VB.TextBox FECHA 
            DataField       =   "FECHA"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "d/M/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   9240
            TabIndex        =   8
            ToolTipText     =   "Conclusão"
            Top             =   225
            Width           =   1095
         End
         Begin VB.TextBox PFECH 
            DataField       =   "PFECH"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "d/M/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   7575
            Locked          =   -1  'True
            TabIndex        =   6
            ToolTipText     =   "Previsão de término"
            Top             =   225
            Width           =   1215
         End
         Begin VB.TextBox Abertura 
            DataField       =   "PEDD"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "d/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   6225
            Locked          =   -1  'True
            TabIndex        =   5
            Tag             =   "1"
            ToolTipText     =   "Data da Abertura da ODS"
            Top             =   225
            Width           =   1215
         End
         Begin VB.TextBox edPedido 
            DataField       =   "PEDN"
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   4485
            TabIndex        =   4
            ToolTipText     =   "Pedido"
            Top             =   225
            Width           =   1575
         End
         Begin VB.CommandButton btnF3PrevTermino 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   8790
            Style           =   1  'Graphical
            TabIndex        =   7
            ToolTipText     =   "Chama tabela"
            Top             =   225
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.CommandButton btnF3Conclusão 
            Caption         =   "..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   10320
            Style           =   1  'Graphical
            TabIndex        =   9
            ToolTipText     =   "Chama tabela"
            Top             =   225
            Width           =   375
         End
         Begin VB.TextBox Relatorio 
            DataField       =   "RELATÓRIO"
            DataSource      =   "Adodc1"
            Height          =   855
            Left            =   0
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   17
            ToolTipText     =   "Relatório"
            Top             =   3480
            Width           =   6735
         End
         Begin VB.CommandButton btnGuiaEntrega 
            Caption         =   "Ver Guia de Entrega"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   11160
            TabIndex        =   135
            Top             =   5520
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.CommandButton btnGuiaComAtividades 
            Caption         =   "Ordem de Execução com Atividades"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   660
            Left            =   10440
            TabIndex        =   111
            Top             =   2640
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.CheckBox chkIndisponivel 
            Caption         =   "Indisponivel para execução."
            DataField       =   "indisponivel"
            DataSource      =   "Adodc1"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   435
            Left            =   10560
            TabIndex        =   109
            Top             =   2280
            Visible         =   0   'False
            Width           =   1695
         End
         Begin VB.Label LabelODS 
            Caption         =   " ODI"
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
            Index           =   24
            Left            =   3495
            TabIndex        =   182
            Top             =   0
            Width           =   855
         End
         Begin VB.Label LabelODS 
            Caption         =   "ODS Principal"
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
            Index           =   22
            Left            =   0
            TabIndex        =   162
            Top             =   0
            Width           =   1215
         End
         Begin VB.Label LabelODS 
            Caption         =   "Impactante"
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
            Index           =   21
            Left            =   11280
            TabIndex        =   153
            Top             =   3240
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "RT Utilizada"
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
            Index           =   16
            Left            =   7080
            TabIndex        =   151
            Top             =   3840
            Width           =   1095
         End
         Begin VB.Label LabelODS 
            Caption         =   "Executante"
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
            Index           =   13
            Left            =   7080
            TabIndex        =   150
            Top             =   3240
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Unidade"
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
            Index           =   9
            Left            =   30
            TabIndex        =   125
            Top             =   1200
            Width           =   855
         End
         Begin VB.Label LabelODS 
            Caption         =   "Código Equipamento"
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
            Index           =   10
            Left            =   930
            TabIndex        =   124
            Top             =   1200
            Width           =   1575
         End
         Begin VB.Label LabelODS 
            Caption         =   "Descrição do Equipamento"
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
            Index           =   11
            Left            =   3660
            TabIndex        =   123
            Top             =   1200
            Width           =   3255
         End
         Begin VB.Label LabelODS 
            Caption         =   "Relatório"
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
            Index           =   20
            Left            =   0
            TabIndex        =   99
            Top             =   3240
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Situação"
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
            Index           =   19
            Left            =   7080
            TabIndex        =   98
            Top             =   2025
            Width           =   2775
         End
         Begin VB.Label LabelODS 
            Caption         =   "Descrição do serviço"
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
            Index           =   18
            Left            =   0
            TabIndex        =   97
            Top             =   2025
            Width           =   2775
         End
         Begin VB.Label LabelODS 
            Caption         =   "Solicitante"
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
            Index           =   17
            Left            =   6840
            TabIndex        =   96
            Top             =   555
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Prioridade"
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
            Index           =   15
            Left            =   4920
            TabIndex        =   95
            Top             =   555
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Classificação"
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
            Index           =   14
            Left            =   3000
            TabIndex        =   94
            Top             =   555
            Width           =   1575
         End
         Begin VB.Label LabelODS 
            Caption         =   "Conclusão"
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
            Index           =   7
            Left            =   9255
            TabIndex        =   93
            Top             =   0
            Width           =   1215
         End
         Begin VB.Label LabelODS 
            Caption         =   "Prev. Término"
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
            Index           =   6
            Left            =   7575
            TabIndex        =   92
            Top             =   0
            Width           =   1215
         End
         Begin VB.Label LabelODS 
            Caption         =   "Data Abertura"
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
            Index           =   3
            Left            =   6225
            TabIndex        =   91
            Top             =   0
            Width           =   1335
         End
         Begin VB.Label LabelODS 
            Caption         =   " Pedido"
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
            Index           =   2
            Left            =   4620
            TabIndex        =   90
            Top             =   0
            Width           =   855
         End
         Begin VB.Label LabelODS 
            Caption         =   "Estrutura"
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
            Index           =   8
            Left            =   0
            TabIndex        =   89
            Top             =   555
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Cliente"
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
            Index           =   1
            Left            =   1470
            TabIndex        =   88
            Top             =   555
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Titular"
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
            Index           =   0
            Left            =   1440
            TabIndex        =   87
            Top             =   0
            Width           =   855
         End
      End
      Begin VB.Frame FrameDiario 
         BorderStyle     =   0  'None
         Height          =   5535
         Left            =   -74880
         TabIndex        =   82
         Top             =   540
         Width           =   12375
         Begin VB.CommandButton btnAlterar 
            Height          =   495
            Left            =   5797
            Picture         =   "ODSVisual.frx":3523
            Style           =   1  'Graphical
            TabIndex        =   142
            ToolTipText     =   "Altera registro"
            Top             =   5010
            Width           =   495
         End
         Begin VB.CommandButton btnVisualizar 
            Height          =   495
            Left            =   5182
            Picture         =   "ODSVisual.frx":3625
            Style           =   1  'Graphical
            TabIndex        =   141
            ToolTipText     =   "Visualizar"
            Top             =   5010
            Width           =   495
         End
         Begin VB.CommandButton btnNovoReg 
            Height          =   495
            Left            =   6412
            Picture         =   "ODSVisual.frx":3797
            Style           =   1  'Graphical
            TabIndex        =   140
            ToolTipText     =   "Nova informação"
            Top             =   5010
            Width           =   495
         End
         Begin VB.TextBox Text3 
            DataField       =   "DESCR_DIARIO"
            DataSource      =   "Adodc2"
            Height          =   855
            Left            =   0
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   138
            Top             =   4080
            Width           =   12255
         End
         Begin VB.CommandButton btnExcluirDiario 
            Height          =   495
            Left            =   7027
            Picture         =   "ODSVisual.frx":3899
            Style           =   1  'Graphical
            TabIndex        =   84
            ToolTipText     =   "Excluir informação"
            Top             =   5010
            Width           =   495
         End
         Begin MSDataListLib.DataCombo DataCombo1 
            Bindings        =   "ODSVisual.frx":3A0B
            DataField       =   "RESP PN"
            DataSource      =   "Adodc2"
            Height          =   315
            Left            =   0
            TabIndex        =   83
            Top             =   5040
            Visible         =   0   'False
            Width           =   1350
            _ExtentX        =   2381
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "SIGLA"
            Text            =   "DataCombo1"
            Object.DataMember      =   ""
         End
         Begin MSAdodcLib.Adodc Adodc9 
            Height          =   345
            Left            =   3240
            Top             =   5040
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
            Caption         =   "Adodc9"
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
         Begin MSAdodcLib.Adodc Adodc2 
            Height          =   345
            Left            =   1320
            Top             =   5040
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
            Connect         =   ""
            OLEDBString     =   ""
            OLEDBFile       =   ""
            DataSourceName  =   ""
            OtherAttributes =   ""
            UserName        =   ""
            Password        =   ""
            RecordSource    =   ""
            Caption         =   "Adodc2"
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
         Begin MSDataGridLib.DataGrid DataGrid1 
            Bindings        =   "ODSVisual.frx":3A20
            Height          =   3615
            Left            =   0
            TabIndex        =   85
            Top             =   120
            Width           =   12255
            _ExtentX        =   21616
            _ExtentY        =   6376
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
            ColumnCount     =   3
            BeginProperty Column00 
               DataField       =   "CONCLUIDO"
               Caption         =   "Data"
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
               DataField       =   "RESP_PN"
               Caption         =   "Responsável"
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
               DataField       =   "DESCR_DIARIO"
               Caption         =   "Informação"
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
                  ColumnWidth     =   1005,165
               EndProperty
               BeginProperty Column01 
                  Object.Visible         =   -1  'True
                  ColumnWidth     =   1995,024
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   8700,095
               EndProperty
            EndProperty
         End
         Begin VB.Label LabelODS 
            Caption         =   "Detalhe do campo de Informação"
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
            Index           =   5
            Left            =   0
            TabIndex        =   139
            Top             =   3840
            Width           =   3015
         End
      End
      Begin VB.Frame FramePlanejamento 
         BorderStyle     =   0  'None
         Height          =   5655
         Left            =   -74880
         TabIndex        =   28
         Top             =   453
         Width           =   12285
         Begin MSAdodcLib.Adodc AdoItens 
            Height          =   330
            Left            =   735
            Top             =   5145
            Visible         =   0   'False
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   582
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
            Caption         =   "AdoItens"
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
         Begin VB.CommandButton btnExcluiAtiv 
            Height          =   315
            Left            =   1560
            Picture         =   "ODSVisual.frx":3A35
            Style           =   1  'Graphical
            TabIndex        =   104
            ToolTipText     =   "Exclui registro"
            Top             =   490
            Width           =   375
         End
         Begin VB.CommandButton btnUltimoRegAtiv 
            Height          =   315
            Left            =   1170
            Picture         =   "ODSVisual.frx":3BA7
            Style           =   1  'Graphical
            TabIndex        =   103
            ToolTipText     =   "Último registro"
            Top             =   490
            Width           =   375
         End
         Begin VB.CommandButton btnAvancaRegAtiv 
            Height          =   315
            Left            =   825
            Picture         =   "ODSVisual.frx":3CA9
            Style           =   1  'Graphical
            TabIndex        =   102
            ToolTipText     =   "Avança registro"
            Top             =   490
            Width           =   375
         End
         Begin VB.CommandButton btnVoltaRegAtiv 
            Height          =   315
            Left            =   465
            Picture         =   "ODSVisual.frx":3E1B
            Style           =   1  'Graphical
            TabIndex        =   101
            ToolTipText     =   "Volta um registro"
            Top             =   490
            Width           =   375
         End
         Begin VB.CommandButton btnPrimeiroRegAtiv 
            Height          =   315
            Left            =   90
            Picture         =   "ODSVisual.frx":3F8D
            Style           =   1  'Graphical
            TabIndex        =   100
            ToolTipText     =   "Primeiro registro"
            Top             =   490
            Width           =   375
         End
         Begin VB.Frame Frame1 
            Height          =   4920
            Left            =   0
            TabIndex        =   30
            Top             =   765
            Width           =   12240
            Begin MSDataGridLib.DataGrid dgItens 
               Bindings        =   "ODSVisual.frx":408F
               Height          =   4680
               Left            =   90
               TabIndex        =   31
               Top             =   120
               Width           =   11925
               _ExtentX        =   21034
               _ExtentY        =   8255
               _Version        =   393216
               AllowUpdate     =   -1  'True
               HeadLines       =   1
               RowHeight       =   39
               FormatLocked    =   -1  'True
               AllowAddNew     =   -1  'True
               AllowDelete     =   -1  'True
               BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   7.5
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ColumnCount     =   8
               BeginProperty Column00 
                  DataField       =   "ATIVIDADE"
                  Caption         =   "Ativ"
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
                  DataField       =   "PROV NECES"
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
               BeginProperty Column02 
                  DataField       =   "RESP PN"
                  Caption         =   "Resp"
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
                  DataField       =   "DATA SOLIC"
                  Caption         =   "P. Início"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   1
                     Format          =   "d/M/yy"
                     HaveTrueFalseNull=   0
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   3
                  EndProperty
               EndProperty
               BeginProperty Column04 
                  DataField       =   "DATA PN"
                  Caption         =   "P. Término"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   1
                     Format          =   "d/M/yy"
                     HaveTrueFalseNull=   0
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   3
                  EndProperty
               EndProperty
               BeginProperty Column05 
                  DataField       =   "CONCLUÍDO"
                  Caption         =   "Concluído"
                  BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                     Type            =   1
                     Format          =   "d/M/yy"
                     HaveTrueFalseNull=   0
                     FirstDayOfWeek  =   0
                     FirstWeekOfYear =   0
                     LCID            =   1046
                     SubFormatType   =   3
                  EndProperty
               EndProperty
               BeginProperty Column06 
                  DataField       =   "DURACAO"
                  Caption         =   "Duração"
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
                  DataField       =   "OBSERVAÇÃO"
                  Caption         =   "Observação"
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
                     Locked          =   -1  'True
                     ColumnWidth     =   329,953
                  EndProperty
                  BeginProperty Column01 
                     WrapText        =   -1  'True
                     ColumnWidth     =   1844,787
                  EndProperty
                  BeginProperty Column02 
                     WrapText        =   -1  'True
                     ColumnWidth     =   645,165
                  EndProperty
                  BeginProperty Column03 
                     ColumnWidth     =   780,095
                  EndProperty
                  BeginProperty Column04 
                     ColumnWidth     =   750,047
                  EndProperty
                  BeginProperty Column05 
                     ColumnWidth     =   720
                  EndProperty
                  BeginProperty Column06 
                     ColumnWidth     =   720
                  EndProperty
                  BeginProperty Column07 
                     ColumnWidth     =   5595,024
                  EndProperty
               EndProperty
            End
         End
         Begin VB.TextBox TerminoAnt 
            Height          =   285
            Left            =   6690
            TabIndex        =   29
            Text            =   "Text1"
            Top             =   1515
            Visible         =   0   'False
            Width           =   855
         End
         Begin MSDataListLib.DataCombo DataCombo3 
            Bindings        =   "ODSVisual.frx":40A6
            DataField       =   "RESP PN"
            DataMember      =   "Providências"
            DataSource      =   "DataEnvironment1"
            Height          =   315
            Left            =   9405
            TabIndex        =   32
            Top             =   3180
            Visible         =   0   'False
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "RESP PN"
            Text            =   "DataCombo1"
            Object.DataMember      =   "Responsável"
         End
         Begin VB.Label LabelPlanejamento 
            Caption         =   "Prev. Inic. Cli"
            Height          =   225
            Index           =   0
            Left            =   5310
            TabIndex        =   37
            Top             =   5040
            Width           =   975
         End
         Begin VB.Label LabelPlanejamento 
            Caption         =   "03/03/1998"
            DataField       =   "PIC"
            DataSource      =   "Adodc1"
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
            Height          =   255
            Index           =   4
            Left            =   5280
            TabIndex        =   36
            Top             =   5250
            Width           =   1050
         End
         Begin VB.Line Line12 
            Visible         =   0   'False
            X1              =   1875
            X2              =   12075
            Y1              =   5160
            Y2              =   5160
         End
         Begin VB.Line Line11 
            Visible         =   0   'False
            X1              =   1875
            X2              =   12075
            Y1              =   4560
            Y2              =   4560
         End
         Begin VB.Line Line10 
            Visible         =   0   'False
            X1              =   1875
            X2              =   12075
            Y1              =   3960
            Y2              =   3960
         End
         Begin VB.Line Line9 
            Visible         =   0   'False
            X1              =   1875
            X2              =   12075
            Y1              =   3360
            Y2              =   3360
         End
         Begin VB.Line Line8 
            Visible         =   0   'False
            X1              =   1875
            X2              =   12075
            Y1              =   2760
            Y2              =   2760
         End
         Begin VB.Line Line7 
            Visible         =   0   'False
            X1              =   1875
            X2              =   12075
            Y1              =   2160
            Y2              =   2160
         End
         Begin VB.Line Line6 
            Visible         =   0   'False
            X1              =   1875
            X2              =   12075
            Y1              =   1560
            Y2              =   1560
         End
         Begin VB.Label lblretAtiv8RData2 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   81
            Top             =   5520
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv8PData2 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   80
            Top             =   5325
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv7RData2 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   79
            Top             =   4890
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv7PData2 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   78
            Top             =   4710
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv6RData2 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   77
            Top             =   4290
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv6PData2 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   76
            Top             =   4110
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv5RData2 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   75
            Top             =   3690
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv5PData2 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   74
            Top             =   3510
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv4RData2 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   73
            Top             =   3090
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv4PData2 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   72
            Top             =   2910
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv3RData2 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   71
            Top             =   2490
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv3PData2 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   70
            Top             =   2310
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv2RData2 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   69
            Top             =   1890
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv2PData2 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   68
            Top             =   1710
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv1RData2 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   67
            Top             =   1290
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv1PData2 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   10515
            TabIndex        =   66
            Top             =   1110
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv8RData1 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   65
            Top             =   5490
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv8PData1 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   64
            Top             =   5310
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv7RData1 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   63
            Top             =   4890
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv7PData1 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   62
            Top             =   4710
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv6RData1 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   61
            Top             =   4290
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv6PData1 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   60
            Top             =   4110
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv5RData1 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   59
            Top             =   3690
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv5PData1 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   58
            Top             =   3510
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv4RData1 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   57
            Top             =   3090
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv4PData1 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   56
            Top             =   2910
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv3RData1 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   55
            Top             =   2490
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv3PData1 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   54
            Top             =   2310
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv2RData1 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   53
            Top             =   1890
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv2PData1 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   52
            Top             =   1710
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv1RData1 
            AutoSize        =   -1  'True
            Caption         =   "Real.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   51
            Top             =   1290
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblretAtiv1PData1 
            AutoSize        =   -1  'True
            Caption         =   "Prev.11/11/11"
            Height          =   195
            Left            =   6270
            TabIndex        =   50
            Top             =   1110
            Visible         =   0   'False
            Width           =   1065
         End
         Begin VB.Label lblErroAtiv8 
            Caption         =   "Erro nesta atividade"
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
            Height          =   165
            Left            =   7995
            TabIndex        =   49
            Top             =   5400
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.Label lblErroAtiv7 
            Caption         =   "Erro nesta atividade"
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
            Height          =   165
            Left            =   7995
            TabIndex        =   48
            Top             =   4800
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.Label lblErroAtiv6 
            Caption         =   "Erro nesta atividade"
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
            Height          =   165
            Left            =   7995
            TabIndex        =   47
            Top             =   4200
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.Label lblErroAtiv5 
            Caption         =   "Erro nesta atividade"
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
            Height          =   165
            Left            =   7995
            TabIndex        =   46
            Top             =   3540
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.Label lblErroAtiv4 
            Caption         =   "Erro nesta atividade"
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
            Height          =   165
            Left            =   7995
            TabIndex        =   45
            Top             =   2940
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.Label lblErroAtiv3 
            Caption         =   "Erro nesta atividade"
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
            Height          =   165
            Left            =   8010
            TabIndex        =   44
            Top             =   2400
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.Label lblErroAtiv2 
            Caption         =   "Erro nesta atividade"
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
            Height          =   165
            Left            =   7995
            TabIndex        =   43
            Top             =   1740
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.Label lblErroAtiv1 
            Caption         =   "Erro nesta atividade"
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
            Height          =   165
            Left            =   7995
            TabIndex        =   42
            Top             =   1140
            Visible         =   0   'False
            Width           =   1815
         End
         Begin VB.Label Label40 
            Caption         =   "Posição da Atividade"
            Height          =   195
            Left            =   7320
            TabIndex        =   41
            Top             =   840
            Visible         =   0   'False
            Width           =   1575
         End
         Begin VB.Label LabelPlanejamento 
            Caption         =   "Conclusão"
            Height          =   225
            Index           =   3
            Left            =   2490
            TabIndex        =   40
            Top             =   0
            Width           =   975
         End
         Begin VB.Label LabelPlanejamento 
            Caption         =   "Prev. Término"
            Height          =   225
            Index           =   2
            Left            =   1290
            TabIndex        =   39
            Top             =   0
            Width           =   1095
         End
         Begin VB.Label LabelPlanejamento 
            Caption         =   "Prev. Início"
            Height          =   225
            Index           =   1
            Left            =   120
            TabIndex        =   38
            Top             =   0
            Width           =   975
         End
         Begin VB.Shape retAtiv8R 
            FillColor       =   &H000000FF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7725
            Top             =   5520
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv7R 
            FillColor       =   &H000000FF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7725
            Top             =   4920
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv6R 
            FillColor       =   &H000000FF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7725
            Top             =   4320
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv5R 
            FillColor       =   &H000000FF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7725
            Top             =   3720
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv4R 
            FillColor       =   &H000000FF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7725
            Top             =   3120
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv3R 
            FillColor       =   &H000000FF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7725
            Top             =   2520
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv2R 
            FillColor       =   &H000000FF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7710
            Top             =   1920
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv1R 
            FillColor       =   &H000000FF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7605
            Top             =   1320
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv8P 
            FillColor       =   &H0000FFFF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7365
            Top             =   5340
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv7P 
            FillColor       =   &H0000FFFF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7350
            Top             =   4725
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv6P 
            FillColor       =   &H0000FFFF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7365
            Top             =   4140
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv5P 
            FillColor       =   &H0000FFFF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7365
            Top             =   3540
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv4P 
            FillColor       =   &H0000FFFF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7350
            Top             =   2940
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv3P 
            FillColor       =   &H0000FFFF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7365
            Top             =   2340
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv2P 
            FillColor       =   &H0000FFFF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7365
            Top             =   1740
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Shape retAtiv1P 
            FillColor       =   &H0000FFFF&
            FillStyle       =   0  'Solid
            Height          =   195
            Left            =   7365
            Top             =   1140
            Visible         =   0   'False
            Width           =   2775
         End
         Begin VB.Label LabelPlanejamento 
            Caption         =   "03/03/1998"
            DataField       =   "PROGR INÍCIO"
            DataSource      =   "Adodc1"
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
            Height          =   255
            Index           =   5
            Left            =   90
            TabIndex        =   35
            Top             =   240
            Width           =   1035
         End
         Begin VB.Label LabelPlanejamento 
            Caption         =   "03/03/1998"
            DataField       =   "PFECH"
            DataSource      =   "Adodc1"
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
            Height          =   255
            Index           =   6
            Left            =   1290
            TabIndex        =   34
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label LabelPlanejamento 
            Caption         =   "03/03/1998"
            DataField       =   "FECHA"
            DataSource      =   "Adodc1"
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
            Height          =   255
            Index           =   7
            Left            =   2490
            TabIndex        =   33
            Top             =   240
            Width           =   1065
         End
      End
      Begin MSDataGridLib.DataGrid DataGrid4 
         Bindings        =   "ODSVisual.frx":40D2
         Height          =   4155
         Left            =   -74880
         TabIndex        =   163
         Top             =   600
         Width           =   12255
         _ExtentX        =   21616
         _ExtentY        =   7329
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
         ColumnCount     =   11
         BeginProperty Column00 
            DataField       =   "ods"
            Caption         =   "Ods"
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
            DataField       =   "arquivo"
            Caption         =   "Titular"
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
            DataField       =   "peds"
            Caption         =   "Cliente"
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
            DataField       =   "PEDN"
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
         BeginProperty Column04 
            DataField       =   "pedd"
            Caption         =   "Abertura"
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
            DataField       =   "pfech"
            Caption         =   "Prev.Conclusão"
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
            DataField       =   "fecha"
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
         BeginProperty Column07 
            DataField       =   "usina"
            Caption         =   "Estrut."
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
            DataField       =   "unidade"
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
         BeginProperty Column09 
            DataField       =   "equipamento"
            Caption         =   "Equipamento"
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
            DataField       =   "desc1"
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
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               Alignment       =   2
               ColumnWidth     =   810,142
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   645,165
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   900,284
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   1454,74
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column07 
               ColumnWidth     =   599,811
            EndProperty
            BeginProperty Column08 
               ColumnWidth     =   780,095
            EndProperty
            BeginProperty Column09 
               ColumnWidth     =   1995,024
            EndProperty
            BeginProperty Column10 
               ColumnWidth     =   7004,977
            EndProperty
         EndProperty
      End
   End
   Begin VB.Label LabelODS 
      Caption         =   "Turmas Envolvidas"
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
      Index           =   23
      Left            =   0
      TabIndex        =   160
      Top             =   7080
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label lblFom 
      Caption         =   "."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   8520
      TabIndex        =   147
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label25 
      Caption         =   "ODS nº: "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   146
      Top             =   0
      Width           =   975
   End
   Begin VB.Label lblOperacao 
      Caption         =   "Operação atual:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3120
      TabIndex        =   145
      Top             =   0
      Width           =   5055
   End
   Begin VB.Label Label1 
      Caption         =   "ODS"
      Height          =   375
      Left            =   7320
      TabIndex        =   26
      Top             =   7440
      Width           =   375
   End
End
Attribute VB_Name = "frmOdsVisual"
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

Private Declare Function SendMessage Lib "user32" _
        Alias "SendMessageA" (ByVal hwnd As Long, _
        ByVal wMsg As Long, ByVal wParam As Long, _
        lParam As Any) As Long

Const CB_FINDSTRING As Long = &H14C
Const CB_ERR As Long = (-1)

'Publics vars
    Dim cmbClienteCarregado As Boolean
    Dim nDifDiasCron As Integer
    Dim nDifDiasAtiv As Long
    Dim nTamanhoCron As Integer
    Dim lVerErro As Boolean
    Dim lSair As Boolean
    Dim cSQL As String
    Dim nPrimeiraAtividade As Integer
    Dim nUltimaAtividade As Integer
    Dim rstCombo As New ADODB.Recordset
    Dim rstVerGuias As New ADODB.Recordset
Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo Err_Sub

    If cOperacao <> "Incluir" Then
        cODS = Adodc1.Recordset.Fields("ODS").Value
    Else
        cODS = 0
    End If
    
    lSair = False
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox Err.Description
    Resume Exit_Sub
End Sub

Private Sub AdoItens_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo Err_Sub
    If AdoItens.Recordset.AbsolutePosition > 0 Then
        nPrimeiraAtividade = 0 & AdoItens.Recordset.Fields("ATIVIDADE").Value
        nUltimaAtividade = AdoItens.Recordset.RecordCount
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub

End Sub

Private Sub btnAbrirDoc_Click()
On Error GoTo Err_Sub

OpenIt Me, App.Path & "\AnexosOds\" & Adodc8.Recordset!NomeNovo
   
Exit_Sub:
    Exit Sub

Err_Sub:
    Select Case Err.Number
        Case 53
            cErro = "Desculpe-me, mas não encontrei o aplicativo " & DataGrid2.Columns(2).Text
        Case Else
            cErro = Err.Description
    End Select
    
    MsgBox cErro
    Resume Exit_Sub
End Sub

Private Sub btnAlterar_Click()
On Error GoTo Errado

    If Not Adodc2.Recordset.EOF Then
        If Adodc2.Recordset!RESP_PN = cNomeUsuario Then
            strOperacaoInformacao = "Alterar"
            rstInformacao.Open "select * from ODS_Diario where ID=" & Adodc2.Recordset!ID, cnn, adOpenKeyset, adLockOptimistic
                
            If Not rstInformacao.EOF Then
                n = Adodc2.Recordset.AbsolutePosition
                frmInformacao.Show vbModal, Me
                Adodc2.Refresh
                Adodc2.Recordset.AbsolutePosition = n
            Else
                MsgBox "Não há informação selecionada para alteração."
                rstInformacao.Close
                Exit Sub
            End If
        Else
            MsgBox "Somente o Sr. " & Adodc2.Recordset!RESP_PN & " pode alterar esta informação."
        End If
    Else
        MsgBox "Não há informação selecionada para alteração."
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnAlterarOds_Click()
On Error GoTo Errado
    
    If IsNull(Adodc1.Recordset!FECHA) Then
        cOperacao = "Alterar"
        Unload Me
        frmOdsVisual.Show vbModal
    Else
        MsgBox "ODS não liberada para edição pois já está concluida."
        Exit Sub
    End If

Exit_SemErro:
    Exit Sub
Errado:

    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnAnexar_Click()
'Tratamento de erros
On Error GoTo Errado
Dim ArquivoOriginal As String
Dim NomeOrig As String
Dim NovoNome As String
Dim Ext As String
Dim rstDocumento As New ADODB.Recordset
Dim str

    dialogoAnexarDoc.InitDir = App.Path
    dialogoAnexarDoc.ShowOpen
    ArquivoOriginal = dialogoAnexarDoc.FileName
    
    With rstDocumento
        .Open "select * from ods_documentos order by id", cnn, adOpenKeyset, adLockOptimistic
        .AddNew
        !ODS = Adodc1.Recordset!ODS
        !CaminhoOriginal = ArquivoOriginal
        !equipamento = Adodc1.Recordset!COD_EQUIP
        .Update
        intSeq = !ID
        .Close
        .Open "select * from ods_documentos where id=" & intSeq, cnn, adOpenKeyset, adLockOptimistic
        
        NovoNome = !ODS & "_" & !ID & "_" & ParseFileName(ArquivoOriginal)
        !NomeNovo = NovoNome
        
        !caminhonovo = App.Path & "\AnexosOds\" & NovoNome
        FileCopy ArquivoOriginal, !caminhonovo
        
        
        .Update
        .Close
    End With
    
Adodc8.Refresh

Exit_SemErro:
    Exit Sub
Errado:

    If Err.Number = 32755 Then
    Else
        MsgBox Err.Description
    End If
    
    Resume Exit_SemErro
    
End Sub

Private Sub btnAvancaRegAtiv_Click()
On Error GoTo Err_btnAvancaReg_Click
    If (nPrimeiraAtividade + 16) > nUltimaAtividade Then
        AdoItens.Recordset.MoveLast
        AdoItens.Recordset.Move -6
        
        If AdoItens.Recordset.RecordCount > 8 Then
            lblretAtiv8PData1.Visible = False
            lblretAtiv8PData2.Visible = False
            lblretAtiv8RData1.Visible = False
            lblretAtiv8RData2.Visible = False
            lblErroAtiv8.Visible = False
        End If
    Else
        AdoItens.Recordset.Move 8
    End If
    
Exit_btnAvancaReg_Click:
    Exit Sub

Err_btnAvancaReg_Click:
    MsgBox Err.Description
    
    Resume Exit_btnAvancaReg_Click
End Sub

Private Sub btnEnviarGuia_Click()
On Error GoTo Errado
Dim str As String
        
    If cPlanejamento Then
        If Me.FECHA = "" Then
            MsgBox "Esta ODS não tem data de conclusão."
            Exit Sub
        ElseIf chkAguardando Then
            MsgBox "Esta ODS está aguardando relatório."
            Exit Sub
        Else
            str = "SELECT * from ods where ods=" & Adodc1.Recordset.Fields("ODS")
            
            rstGuiaEntrega.Open str, cnn, adOpenStatic, adLockReadOnly
            
            frmRelatorioEntrega.Frame2.Visible = False
            frmRelatorioEntrega.txtEmitente = cNomeUsuario
            
            frmRelatorioEntrega.Show vbModal, Me
            
            If rstGuiaEntrega.State = adStateOpen Then rstGuiaEntrega.Close
            
            
        End If
    Else
        MsgBox "Voce não tem permissão para enviar guia de entrega. Favor entrar em contato com o Planejamento da Manutenção." & vbCrLf & _
                "O envio de Guias de Entrega de Serviços está centralizada na Area de Planejamento da Manutenção.", vbInformation, "CEM-VB"
        Exit Sub
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

    

End Sub

Private Sub btnExcluiAtiv_Click()
On Error GoTo Err_Sub
    Dim cSQL As String
    Dim cAtiv As String
    
    If AdoItens.Recordset.RecordCount > 0 Then
        If MsgBox("Você deseja realmente excluir um registro", vbOKCancel, "Atenção!") = vbOK Then
            AdoItens.Recordset.Delete
        End If
    End If
Exit_Err_Sub:
    Exit Sub

Err_Sub:
    MsgBox "Erro " & Err.Description
    
    Resume Exit_Err_Sub
End Sub

Private Sub btnexcluir_Click()
On Error GoTo Err_Sub
    If MsgBox("Você deseja realmente excluir um registro", vbOKCancel, "Atenção!") = vbOK Then
        'Kill (Adodc8.Recordset!caminhonovo)
        Adodc8.Recordset.Delete 1
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox Err.Description
    Resume Exit_Sub
End Sub
Private Sub btnExcluirDiario_Click()
On Error GoTo Err_Sub

    If Adodc2.Recordset.RecordCount > 0 Then
        If Adodc2.Recordset!RESP_PN = cNomeUsuario Then
            If MsgBox("Você deseja realmente excluir este item", vbOKCancel, "Atenção!") = vbOK Then
                Adodc2.Recordset.Delete 1
            End If
        Else
            MsgBox "Somente o Sr. " & Adodc2.Recordset!RESP_PN & " poderá excluir esta informação."
        End If
    Else
        MsgBox "Não há informações para excluir."
    End If
    
Exit_Err_Sub:
    Exit Sub

Err_Sub:
    MsgBox "Erro " & Err.Description
    
    Resume Exit_Err_Sub
End Sub

Private Sub btnF3Cliente_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - Clientes"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("CLIENTE").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("CLIENTE").Value
    End If
    
    frmF3.Adodc1.RecordSource = "Select NomeReduzido, Nome From CLIENTES ORDER BY Nome"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("CLIENTE").Value = cRetorno1
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub

End Sub

Private Sub btnF3ClienteEMAE_Click()
On Error GoTo Errado
    frmF3.lblTabela.Caption = "CEM - Solicitante"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("PEDS").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("PEDS").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT * FROM PEDS ORDER BY PEDS1"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("PEDS").Value = cRetorno1
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnF3CodEquipo_Click()
On Error GoTo Err_Sub
    
    If cTermica Then
        frmPesqEquipamentoLt.Show vbModal, frmOdsLista
    Else
        frmPesqEquipamento.Show vbModal, frmOdsLista
    End If
        
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3Conclusão_Click()
On Error GoTo Err_Sub
        
    If cPlanejamento Then
        Calendar1.Top = FECHA.Top + FECHA.Height
        Calendar1.Left = FECHA.Left - Calendar1.Width + FECHA.Width
    
        If (FECHA.Text <> "") Or IsNull(FECHA) Then
            Calendar1.Value = FECHA.Text
        Else
            Calendar1.Value = Date
        End If
        
        Set oObjeto = FECHA
        
        Calendar1.Visible = True
        Calendar1.SetFocus
    Else
        MsgBox "Voce não tem permissão para fechar ODS. Favor entrar em contato com o Planejamento." & vbCrLf & _
                "O fechamento de ODS's está centralizada na Area de Planejamento.", vbInformation, "CEM-VB"
        Exit Sub
    End If

Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub

End Sub

Private Sub btnF3DataAbertura_Click()
On Error GoTo Err_Sub

    Calendar1.Top = Abertura.Top + Abertura.Height
    Calendar1.Left = Abertura.Left
    If Abertura.Text <> "" Then
        Calendar1.Value = Abertura.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = Abertura
    
    Calendar1.Visible = True
    Calendar1.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub

End Sub

Private Sub btnF3DataDiário_Click()
On Error GoTo Err_Sub
    'Tentei de várias formas utilizar o F3 na grade p/ chamar o responsável , mas
    'ao fechar a tela do F3, a grade voltava p/ a linha 1 e gerava um erro indeterminado
    'ao gravar o item
'    If Adodc2.Recordset.RecordCount = 0 Then
'        Adodc2.Recordset.AddNew
'    End If
'    If DataGrid1.Columns(0).Text <> "" Then
'        Calendar1.Value = DataGrid1.Columns(0).Text
'    End If
'
'    Calendar1.Visible = True
'    Calendar1.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3DataEMAE_Click()
On Error GoTo Err_Sub
    Calendar1.Top = PInicio.Top + PInicio.Height
    Calendar1.Left = PInicio.Left

    If PInicio.Text <> "" Then
        Calendar1.Value = PInicio.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = PInicio
    
    Calendar1.Visible = True
    Calendar1.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3Estrutura_Click()
On Error GoTo Errado
    frmF3.lblTabela.Caption = "CEM - USINA"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("USINA").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("USINA").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT * FROM USINA ORDER BY USINA"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("USINA").Value = cRetorno1
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub btnF3PrevTermino_Click()
On Error GoTo Err_Sub
    Calendar1.Top = PFECH.Top + PFECH.Height
    Calendar1.Left = PFECH.Left

    If PFECH.Text <> "" Then
        Calendar1.Value = PFECH.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = PFECH
    
    Calendar1.Visible = True
    Calendar1.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3Titular_Click()
On Error GoTo Errado
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("ARQUIVO").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("ARQUIVO").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT SIGLA, NOME, CARGO FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY NOME"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("ARQUIVO").Value = cRetorno1
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnF3Unidade_Click()
On Error GoTo Err_Sub
    If IsNull(Adodc1.Recordset.Fields("USINA").Value) Then
        Adodc1.Recordset.Fields("USINA").Value = "UTP"
    End If
    
    If IsNull(Adodc1.Recordset.Fields("UNIDADE").Value) Then
        Adodc1.Recordset.Fields("UNIDADE").Value = "G"
    End If

    frmF3.lblTabela.Caption = "CEM - UNIDADE"
    frmF3.chkAjustar.Value = 1
    frmF3.edProcura.Text = Adodc1.Recordset.Fields("UNIDADE").Value
    frmF3.Adodc1.RecordSource = "SELECT DISTINCT EQ.UNIDADE, EQ.ESTRUTURA FROM EQUIPAMENTOS EQ WHERE EQ.ESTRUTURA = '" & Adodc1.Recordset.Fields("USINA").Value & "' ORDER BY EQ.ESTRUTURA,EQ.UNIDADE"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("UNIDADE").Value = cRetorno1
        'Evento
        Adodc1.Recordset.Fields("COD_EQUIP").Value = ""
        Adodc1.Recordset.Fields("EQUIPAMENTO").Value = ""
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3RTUtilizada_Click()
On Error GoTo Errado

    booIsFom = True
    frmF3.lblTabela.Caption = "RT Utilizada"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("RT").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("RT").Value
    End If
    frmF3.Adodc1.RecordSource = "select [N° do Procedimento],Título from [LISTA DE RTs]"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("RT").Value = cRetorno1 & " - " & cRetorno2
    End If
    booIsFom = False
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnGuiaComAtividades_Click()
On Error GoTo Errado
Dim strSelectRel As String

  Dim strSQL As String
  Dim oConn As New ADODB.Connection
  Dim oRS As New ADODB.Recordset
  
  oConn.CursorLocation = adUseClient
  'estou usando a conexão que ja foi criada no dataenvironment
  oConn.ConnectionString = cStringConnectShape 'Provider=MSDataShape.1;Persist Security Info=True;Data Source=" & cServerSQL & ";User ID=cem_eng_sgcs;Password=sgcs_cem;Initial Catalog=CEM;Data Provider=SQLOLEDB.1"
  'abre a conexão com o banco de dados
  oConn.Open
  'Monta select para o relatório com atividade
   strSelectRel = "select * from ODS where ods=" & Adodc1.Recordset!ODS

  
  'define o comando SHAPE
  strSQL = "SHAPE { "
  strSQL = strSQL & strSelectRel
  strSQL = strSQL & "} AS cmdOds "
  strSQL = strSQL & "APPEND ({ "
  strSQL = strSQL & "SELECT * "
  strSQL = strSQL & "FROM ODS_Itens "
  strSQL = strSQL & "order by atividade "
  strSQL = strSQL & "} AS cmdOdsItens "
  strSQL = strSQL & "RELATE 'ODS' TO 'ODS') "
  strSQL = strSQL & "AS cmdOdsItens "
  oRS.Open strSQL, oConn, adOpenStatic, adLockReadOnly
  
  'atribui o recordset gerado ao datareport
    If oRS.EOF = False Then
        Set rptRelOdsItens.DataSource = oRS
        rptRelOdsItens.Sections("section2").Controls("lbltitulo").Caption = "Ordem de execução de Serviços com Detalhe das Atividades"
        rptRelOdsItens.Sections("section5").Controls("label13").Caption = ""
        rptRelOdsItens.Sections("section5").Controls("label31").Caption = ""
        rptRelOdsItens.Show vbModal, Me
        Me.MousePointer = 0
        oRS.Close
        oConn.Close
        Set oRS = Nothing
        Set oConn = Nothing
        Else
        MsgBox "Não existem dados a serem impressos", vbInformation, "Alerta"
        oRS.Close
        oConn.Close
        Set oRS = Nothing
        Set oConn = Nothing
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnGuiaEntrega_Click()
On Error GoTo Errado
Dim str As String

    str = "SELECT RelatorioOds.*, ODS.* FROM RelatorioOds INNER JOIN ODS ON RelatorioOds.Ods = ODS.ODS"
    str = str & " where RelatorioOds.ods=" & Adodc1.Recordset!ODS
    rstGuiaEntrega.Open str, cnn, adOpenStatic, adLockReadOnly
    
    booVerguia = True
    frmRelatorioEntrega.Show vbModal, Me
    
    If rstGuiaEntrega.State = adStateOpen Then rstGuiaEntrega.Close
    
    booVerguia = False
    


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
        MsgBox "Desculpe-me, mas você não digitou o número da ODS p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        'Como o Find só procura do reg. posicionado p/ frente...
        Adodc1.Recordset.Find "ODS ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar a ODS " & edProcura.Text
            
            Adodc1.Recordset.MoveFirst
        End If
        VerGuias
    End If
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub btnNovoReg_Click()
On Error GoTo Errado

    strOperacaoInformacao = "Incluir"
    frmInformacao.Show vbModal, Me
    With Adodc2
    .Refresh
    If Not .Recordset.EOF Then .Recordset.MoveLast
    End With

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnOk_Click()
On Error GoTo Err_Sub
    Dim rst As New ADODB.Recordset
    Dim lErro As Boolean
    Dim vCampo As Variant
    Dim cInformacao As String
    Dim cSolicitante As String
    
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
     
    lSair = True
    
    If (cOperacao = "Incluir") Or (cOperacao = "Alterar") Then
        
        If Not Requerido(Me) Then
            Screen.MousePointer = vbDefault
            Exit Sub
        End If
        
        If txtPrevisaoHH = "" Then txtPrevisaoHH = Val(txtPrevisaoHH)
        If txtHHUtilizadas = "" Then txtHHUtilizadas = Val(txtHHUtilizadas)
        
        If (cOperacao = "Alterar") Then
            If Adodc1.Recordset!ODS = txtODSPrincipal Then
                MsgBox "O numero da ODS Principal não pode ser igual ao numero desta ODS."
                GoTo Exit_Err_Sub
            End If
        End If
                
        If Not IsNull(Me.FECHA) And (Me.FECHA <> "") Then
            'Verifica se esta cancelada.
            If Me.chkCancelada = Checked Then
                MsgBox "ODS cancelada não pode ser concluida."
                GoTo Exit_Err_Sub
            End If
            'Verifica se data fechamento maior que data de abertura.
            If (Format(Me.FECHA, "######") < Format(Me.Abertura, "######")) Then
                MsgBox "Data de conclusão não pode ser menor que a data de abertura da ODS."
                GoTo Exit_Err_Sub
            End If
             
            If AdoItens.RecordSource = "" Then
                'Necessário depois que tirei esses linhas do evento movecomplete
                cSQL = "SELECT * FROM ODS_ITENS WHERE ODS=" & cODS & " ORDER BY ATIVIDADE"
                AdoItens.RecordSource = cSQL
                AdoItens.Refresh
            End If
            
            'Verifica se tem atividades abertas.
            Do While Not lErro And Not AdoItens.Recordset.EOF
                lErro = (dgItens.Columns(5) = "")
            
                If Not lErro Then
                    If (CDate(dgItens.Columns(5)) > Date) Or _
                        (CDate(dgItens.Columns(5)) > CDate(Me.FECHA)) Then 'Conclusão
                        lErro = True
                    End If
                End If
            
                AdoItens.Recordset.MoveNext
            Loop
        
            If lErro Then
                Screen.MousePointer = vbDefault 'vbDefault vbHourglass
                Me.LabelPlanejamento.Item(7) = ""
                MsgBox "Desculpe-me, mas você tentou fechar esta ODS, porém ela está indisponível ou existem atividades sem datas de conclusão, datas no futuro ou datas nas atividades maiores que a do fechamento"
                Exit Sub
            End If
            
            'Verifica se tem sub-ods aberta
            With rst
            .Open "SELECT * FROM ODS WHERE ODS_Principal =" & cODS & " AND FECHA IS NULL", cnn, adOpenStatic, adLockReadOnly
            Dim strTemSub As String
            strTemSub = ""
            If .RecordCount > 0 Then
                .MoveFirst
                For i = 1 To .RecordCount Step 1
                    strTemSub = strTemSub & !ODS & ", "
                    .MoveNext
                Next
                MsgBox "Para concluir esta ODS é necessário que as ODSs nº " & strTemSub & " estejam concluidas."
                GoTo Exit_Err_Sub
            End If
            .Close
            End With
        End If
        
        
        'Considerações gerais sobre a gravação da ODS, só chamei uma rotina externa
        'p/ não poluir muito aqui...
        ValidaODS
        cODS = Adodc1.Recordset.Fields("ODS").Value
        
        If (cOperacao = "Incluir") Then
            'Atividades
            If AdoItens.Recordset.RecordCount > 0 Then
                AdoItens.Recordset.MoveFirst
                While Not AdoItens.Recordset.EOF
                    AdoItens.Recordset.Fields("ODS").Value = Adodc1.Recordset.Fields("ODS").Value
                    AdoItens.Recordset.MoveNext
                Wend
                AdoItens.Recordset.MoveFirst
                AdoItens.Recordset.Update
            End If
            
            'Diário
            If Adodc2.RecordSource <> "" Then
                If Adodc2.Recordset.RecordCount > 0 Then
                    Adodc2.Recordset.MoveFirst
                    While Not Adodc2.Recordset.EOF
                        Adodc2.Recordset.Fields("ODS").Value = Adodc1.Recordset.Fields("ODS").Value
                        Adodc2.Recordset.MoveNext
                    Wend
                    Adodc2.Recordset.MoveFirst
                    Adodc2.Recordset.Update
                End If
            End If
               
            'Documentos
            If Adodc8.RecordSource <> "" Then
                If Adodc8.Recordset.State = adStateOpen Then
                    Adodc8.Recordset.MoveFirst
                    While Not Adodc8.Recordset.EOF
                        Adodc8.Recordset.Fields("ODS").Value = Adodc1.Recordset.Fields("ODS").Value
                        Adodc8.Recordset.MoveNext
                    Wend
                    Adodc8.Recordset.MoveFirst
                    Adodc8.Recordset.Update
                End If
            End If
            
            'Grava o numero da ODS no Pedido de Serviço e os demais dados alterados
            'assim o pedido de serviço estará sempre atualizado
            'Não usei a gravação direta no form (como no Orçamento), pq na alteração da ODS,
            'o pedido está fechado
            
            'Aqui há um problema de compatibilidade de campos entre as tabelas ODS e Pedido
            'onde um é caracter e o outro inteiro, sedo assim...
 
           If Me.edPedido <> "" Then
                If IsNumeric(Me.edPedido) Then
                    cInformacao = Me.edPedido
                    cSolicitante = cmbClienteEMAE
                    rst.Open "SELECT * FROM pedidoslt WHERE PEDIDO = " & cInformacao & " and deptosolicitante='" & cSolicitante & "'", cnn, adOpenKeyset, adLockOptimistic
            
                    If Not rst.EOF Then
                        rst!ods_gerada = Adodc1.Recordset.Fields("ODS").Value
                        rst.Update
                        'envia mensagem
                        With rstMensagem
                            .Open "select * from Mensagens", cnn, adOpenKeyset, adLockOptimistic

                            strMensagem = "O pedido de serviço nº " & rst!pedido & " foi analizado criticamente e sua execução foi considerada viável" & _
                                        " e a previsão de conclusão é para o dia " & Adodc1.Recordset.Fields("PFECH").Value & " na ODS nº " & _
                                        Adodc1.Recordset.Fields("ODS").Value & ". Se a previsão de conclusão não atender suas necessidades, favor solicitar" & _
                                        " ao Planejamento da Manutenção uma reavaliação."
                            .AddNew
                            !DATA = Date
                            !de = cNomeUsuario
                            !De_Reg = RegUsusario
                            !para = rst!LiberadoPor
                            !Assunto = "Planejamento de Serviços"
                            !Mensagem = strMensagem
                            !Lida = False
                            !ODS = Adodc1.Recordset.Fields("ODS").Value
                            !pedido = rst!pedido
                            .UpdateBatch adAffectCurrent
                            .Close
                        End With
                    End If
                    rst.Close
                    
                End If
            End If

        End If
        
        If Me.edPedido <> "" Then
        
            If IsNumeric(Me.edPedido) Then
                cInformacao = Me.edPedido
                cSolicitante = cmbClienteEMAE
                rst.Open "SELECT * FROM pedidoslt WHERE PEDIDO = " & cInformacao & " and deptosolicitante='" & cSolicitante & "'", cnn, adOpenKeyset, adLockPessimistic
        
                If Not rst.EOF Then
                    rst!datarr = Adodc1.Recordset.Fields("FECHA").Value
                    rst!ods_gerada = Adodc1.Recordset.Fields("ODS").Value
                    rst!Relatorio = Adodc1.Recordset.Fields("RELATÓRIO").Value
                    rst.Update
                End If
                rst.Close
                
                
            End If
        
         End If
        
        'acerto fom e os da henry borden
        If Not IsNull(Adodc1.Recordset!NFOM) Then
            If IsNumeric(Adodc1.Recordset!NFOM) Then
                If Mid(Adodc1.Recordset!PEDN, 1, 2) = "FO" Then 'verifica se é fom ou os, se for fom faz isto:
                        If cnnFom.State = adStateClosed Then cnnFom.Open strConnectFom
                        rst.Open "select * from TAB_VW_TRANSFERENCIA where n_fom=" & Adodc1.Recordset!NFOM, cnnFom, adOpenKeyset, adLockOptimistic
                        If Not rst.EOF Then
                            rst!n_ods = Adodc1.Recordset!ODS
                            If (rst!CONCLUIDO <> "CONCLUIDO ANALISE" Or IsNull(rst!CONCLUIDO)) Then
                                rst!textdisposicao = Adodc1.Recordset.Fields("RELATÓRIO").Value
                                rst!dt_fim = Adodc1.Recordset.Fields("FECHA").Value
                                rst!FuncExec = Adodc1.Recordset.Fields("EXECUTANTE").Value
                                rst!impactante = Adodc1.Recordset.Fields("IMPACTANTE").Value
                                rst!rt = Adodc1.Recordset.Fields("RT").Value
                                If Not IsNull(Adodc1.Recordset.Fields("FECHA").Value) Then rst!CONCLUIDO = "CONCLUIDO"
                            End If
                            rst.Update
                        End If
                        rst.Close
                ElseIf Mid(Adodc1.Recordset!PEDN, 1, 2) = "OS" Then 'se for os faz isto:
                        If cnnFom.State = adStateClosed Then cnnFom.Open strConnectFom
                        rst.Open "select * from TAB_VW_TRANSFERENCIA where n_fom=" & Adodc1.Recordset!NFOM, cnnFom, adOpenKeyset, adLockOptimistic
                        If Not rst.EOF Then
                            rst!n_ods = Adodc1.Recordset!ODS
                            rst!textdisposicao = Adodc1.Recordset.Fields("RELATÓRIO").Value
                            rst!dt_fim = Adodc1.Recordset.Fields("FECHA").Value
                            rst!FuncExec = Adodc1.Recordset.Fields("EXECUTANTE").Value
                            rst!impactante = Adodc1.Recordset.Fields("IMPACTANTE").Value
                            rst!rt = Adodc1.Recordset.Fields("RT").Value
                            If Not IsNull(Adodc1.Recordset.Fields("FECHA").Value) Then rst!OS_concluido = "CONCLUIDO"
                            rst.Update
                        End If
                        rst.Close
                End If
            End If
        End If
        Unload frmOdsVisual
        
        If IsLoaded("frmODSPedidoLiberado") Then rstPedidos.Requery
        
        If IsLoaded("frmFomLista") Then
            vCampo = rstFom!n_fom
            If cOperacao = "Incluir" Then
                rstFom.Requery
                rstFom.Find "n_fom=" & vCampo, , , 1
            End If
        End If
        
        If IsLoaded("frmOsLista") Then
            vCampo = rstFom![OS Nº]
            If cOperacao = "Incluir" Then
                rstFom.Requery
                rstFom.Find "[OS Nº]=" & vCampo, , , 1
            End If
        End If
        
        If IsLoaded("frmOdsLista") Then
            If cOperacao = "Incluir" Then
                'Unload frmOdsLista
                'frmOdsLista.Show
                rstOds.Requery
                rstOds.MoveLast
            Else: cOperacao = "Alterar"
                vCampo = rstOds!ODS
                rstOds.Requery
                'Necessário o Find devido o apontador se perder devido ao Requery
                'e assim funciona também qdo a tb está filtrada
                rstOds.Find "ODS= " & vCampo, , , 1
            End If
        End If
     
        Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    Else
        Unload frmOdsVisual
    End If
    
   
Exit_Err_Sub:
    Screen.MousePointer = vbDefault
    Exit Sub

Err_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    MsgBox "Erro " & Err.Description
    
    Resume Exit_Err_Sub
End Sub

Private Sub ValidaODS()
On Error GoTo Err_Sub
    Dim rst As New ADODB.Recordset
    Dim nODS As Long
    Dim cInformacao As String
    Dim cString As String
    Dim cString2 As String
    Dim lErro As Boolean
    
    'Acerto o campo dos usuários da ODS (este cpo será usado nos relatórios)
    'O certo é aqui, pois nos itens não daria certo pela situação: qdo se alterar o titular o que fazer p/ apagar o antigo?
    
    Adodc1.Recordset.Fields("USERS") = "CEM/" & Adodc1.Recordset.Fields("ARQUIVO").Value & "/"
    nODS = Val(cODS)
    
    'Acerto pelas atividades
    
'    If AdoItens.Recordset.RecordCount > 0 Then
'        AdoItens.Recordset.MoveFirst
'
'        While Not AdoItens.Recordset.EOF
'            If Not IsNull(AdoItens.Recordset.Fields("RESP PN")) Then
'                cString = AdoItens.Recordset.Fields("RESP PN")
'
'                While Len(cString) > 0
'                    If InStr(cString, "/") > 0 Then
'                        cString2 = Mid(cString, 1, InStr(cString, "/"))
'                    Else
'                        cString2 = cString
'                    End If
'
'                    cString = Mid(cString, InStr(cString, cString2) + Len(cString2), Len(cString))
'                    cString2 = UCase(cString2)
'
'                    If InStr(cString2, "/") > 0 Then
'                        cString2 = Mid(cString2, 1, InStr(cString2, "/") - 1)
'                    End If
'
'                    'Procuro o setor ao qual pertence o responsável pela atividade
'                    'Como o Find só procura do reg. posicionado p/ frente...
'                    Adodc9.Recordset.MoveFirst
'                    Adodc9.Recordset.Find "SIGLA ='" & cString2 & "'", , , 1
'
'                    'Acerto os usuários e setores aos quais a ODS pertence
'                    If InStr(Adodc1.Recordset.Fields("USERS"), cString2) = 0 Then
'                        'Aqui eu coloco os usuários
'                        Adodc1.Recordset.Fields("USERS") = Adodc1.Recordset.Fields("USERS") & cString2 & "/"
'
'                        'Aqui eu coloco o setor
'                        If Not lErro Then   'Como não posso por tudo numa linha só devido ao EOF... (ee linguagem de m...)
'                            If InStr(Adodc1.Recordset.Fields("USERS"), Adodc9.Recordset.Fields("SETOR")) = 0 Then
'                                Adodc1.Recordset.Fields("USERS") = Adodc1.Recordset.Fields("USERS") & Adodc9.Recordset.Fields("SETOR") & "/"
'                            End If
'                        End If
'                    End If
'
'                    'Acerto os usuários e setores que tem atividades abertas
'                    If Not IsNull(AdoItens.Recordset.Fields("CONCLUÍDO")) Then
'                        AdoItens.Recordset.Fields("USERS_ABERTAS") = ""
'                    Else
'                        'Como o nulo não é testado pela função InStr... ee linguagem....
'                        'Aqui eu coloco os usuários
'                        If IsNull(AdoItens.Recordset.Fields("USERS_ABERTAS")) Or InStr(AdoItens.Recordset.Fields("USERS_ABERTAS").Value, cString2) = 0 Then
'                            AdoItens.Recordset.Fields("USERS_ABERTAS") = AdoItens.Recordset.Fields("USERS_ABERTAS") & cString2 & "/"
'                        End If
'
'                        'Aqui eu coloco o setor
'                        If Not lErro Then
'                            If InStr(AdoItens.Recordset.Fields("USERS_ABERTAS"), Adodc9.Recordset.Fields("SETOR")) = 0 Then
'                                AdoItens.Recordset.Fields("USERS_ABERTAS") = AdoItens.Recordset.Fields("USERS_ABERTAS") & Adodc9.Recordset.Fields("SETOR") & "/"
'                            End If
'                        End If
'
'                        'AdoItens.Recordset.Update
'                    End If
'                Wend
'            End If
'
'            AdoItens.Recordset.MoveNext
''        Wend
'
'        'AdoItens.Recordset.MoveFirst
'        'AdoItens.Recordset.Update
'    End If
    
    Adodc1.Recordset.Update
    
    
Exit_Err_Sub:
    Exit Sub

Err_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    
    MsgBox "Erro " & Err.Number & " - " & Err.Description
        
    Resume Exit_Err_Sub
End Sub

Private Sub btnOrdemServico_Click()
On Error GoTo Errado

    rsRelat.Open "select * from ODS where ods=" & Adodc1.Recordset!ODS, cnn, adOpenStatic, adLockReadOnly
    
    If Not rsRelat.EOF Then
        Set rptOrdemServico.DataSource = rsRelat
        
        If cmbEstrutura = "UHB" Or cmbClienteEMAE = "TOH" Then
            If Mid(Adodc1.Recordset!PEDN, 1, 2) = "OS" Then
                rptOrdemServico.Sections("Section2").Controls("lblFom").Caption = "OS nº:- " & Adodc1.Recordset!NFOM
            Else
                rptOrdemServico.Sections("Section2").Controls("lblFom").Caption = "FOM nº:- " & Adodc1.Recordset!NFOM
            End If
        End If
        rptOrdemServico.Show vbModal, Me
    End If
    
    rsRelat.Close


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnPlanejamento_Click(Index As Integer)

    Select Case Index
        Case Is = 0 'editar
            strOperacaoPlanejamento = "Editar"
            frmPlanejaOds.Show vbModal, Me
            AcertaPlanejamento
        Case Is = 1 'acrescentar
            strOperacaoPlanejamento = "Acrescentar"
            frmPlanejaOds.Show vbModal, Me
            AcertaPlanejamento
        Case Is = 2 ' excluir
            If MsgBox("Deseja reajmente excluir o planejamento selecionado?", vbYesNo) = vbYes Then
                adodcPlanejamento.Recordset.Delete adAffectCurrent
                AcertaPlanejamento
            Else
                Exit Sub
            End If
    End Select

End Sub

Private Sub btnPrimeiroReg_Click()
On Error GoTo Err_Sub
    Adodc1.Recordset.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnPrimeiroRegAtiv_Click()
On Error GoTo Err_btnPrimeiroReg_Click
    AdoItens.Recordset.MoveFirst
        
    nPrimeiraAtividade = 1
    
Exit_btnPrimeiroReg_Click:
    Exit Sub

Err_btnPrimeiroReg_Click:
    MsgBox Err.Description
    Resume Exit_btnPrimeiroReg_Click
End Sub
Private Sub btnUltimoRegAtiv_Click()
On Error GoTo Err_btnUltimoReg_Click
    AdoItens.Recordset.MoveLast
    AdoItens.Recordset.Move -6
    
    nPrimeiraAtividade = nUltimaAtividade - 6
    
    If AdoItens.Recordset.RecordCount > 8 Then
        lblretAtiv8PData1.Visible = False
        lblretAtiv8PData2.Visible = False
        lblretAtiv8RData1.Visible = False
        lblretAtiv8RData2.Visible = False
        lblErroAtiv8.Visible = False
    End If
Exit_btnUltimoReg_Click:
    Exit Sub

Err_btnUltimoReg_Click:
    MsgBox Err.Description
    Resume Exit_btnUltimoReg_Click
    
End Sub

Private Sub btnVisualizar_Click()
On Error GoTo Errado

    strOperacaoInformacao = "Visualizar"
    If Not Adodc2.Recordset.EOF Then
        rstInformacao.Open "select * from ODS_Diario where ID=" & Adodc2.Recordset!ID, cnn, adOpenStatic, adLockReadOnly
        
        If Not rstInformacao.EOF Then
            frmInformacao.Show vbModal, Me
        Else
            MsgBox "Não há informação selecionada para visualização."
            rstInformacao.Close
            Exit Sub
        End If
    Else
        MsgBox "Não há informação selecionada para visualização."
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVoltaReg_Click()
On Error GoTo Err_Sub
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Err_Sub
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Err_Sub
    Adodc1.Recordset.MoveLast
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnSair_Click()
On Error GoTo Err_btnSair_Click
        
    If cOperacao <> "Visualizar" Then
        If MsgBox("Você deseja realmente sair deste formulário e perder as alterações ?", vbOKCancel, "Atenção!") = vbOK Then
            'Caso o pedido seja exportado por engano
            
            cnn.Execute "DELETE * FROM ODS WHERE ODS = 0;"
            cnn.Execute "DELETE * FROM ODS_Itens WHERE ODS = 0;"
            
            Adodc1.Recordset.Cancel
            Unload Me
        End If
    Else
        Unload Me
    End If

Exit_btnSair_Click:
    Exit Sub

Err_btnSair_Click:
    'Caso o desfazer não esteja disponível, gerará um erro, assim
    Unload Me
   
    'frmOdsLista.Visible = IsLoaded("frmOdsLista")
    
    Resume Exit_btnSair_Click

End Sub

Private Sub btnVoltaRegAtiv_Click()
On Error GoTo Err_btnVoltaReg_Click
    nPrimeiraAtividade = nPrimeiraAtividade - 8
    
    If nPrimeiraAtividade <= 1 Then
        AdoItens.Recordset.MoveFirst
    Else
        AdoItens.Recordset.Move -8
    End If
    
    
Exit_btnVoltaReg_Click:
    Exit Sub

Err_btnVoltaReg_Click:
    MsgBox Err.Description
    Resume Exit_btnVoltaReg_Click
End Sub

Private Sub Calendar1_DblClick()
On Error GoTo Err_Sub
    If SSTab1.Caption = "Diário" Then
        DataGrid1.Columns(0).Text = Calendar1.Value
        DataGrid1.SetFocus
    Else
        If oObjeto.Enabled Then
            oObjeto.SetFocus
        End If
        oObjeto.Text = Calendar1.Value
    End If
    
    Calendar1_LostFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub Calendar1_LostFocus()
On Error GoTo Err_Sub
    If SSTab1.Caption = "Diário" Then
        DataGrid1.Columns(0).Text = Calendar1.Value
            
        If DataGrid1.Columns(1) = "" Then
            Adodc2.Recordset.Fields("RESP PN").Value = cUsuario
            'Devido ao filtro tem que estar aqui nesta linha
            Adodc2.Recordset.Fields("ODS").Value = Val(cODS)
            Adodc2.Recordset.Update
        End If
    Else
        oObjeto.Text = Calendar1.Value
        oObjeto.SetFocus
    End If
    
    Calendar1.Visible = False
Exit_Sub:
    Exit Sub
Err_Sub:
    Calendar1.Visible = False
    Resume Exit_Sub
End Sub

Private Sub cboExecutante_DropDown()
On Error GoTo Errado

    'preenche combo executante
    If cnnFom.State = adStateClosed Then cnnFom.Open
    Set rstCombo = New ADODB.Recordset
    With rstCombo
        .Open "Select nome from PessoalQQ where local like '%GP%' order by nome", cnn, adOpenStatic, adLockReadOnly
        If Not .EOF Then
            .MoveFirst
            cboExecutante.Clear
            Do While Not .EOF
                If Not IsNull(!NOME) Then cboExecutante.AddItem !NOME
                .MoveNext
            Loop
        End If
        .Close
    End With
    
    If Not IsNull(Adodc1.Recordset.Fields("EXECUTANTE")) Then cboExecutante = Adodc1.Recordset.Fields("EXECUTANTE")

    Set rstCombo = Nothing

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cboRTUtilizada_DropDown()

    If cnnFom.State = adStateClosed Then cnnFom.Open
    Set rstCombo = New ADODB.Recordset
    
    With rstCombo
    'preenche o combo RT
    .Open "select [N° do Procedimento] as RT, [Título] as titulo from [LISTA DE RTs]", cnnFom, adOpenStatic, adLockReadOnly
    If Not .EOF Then
        .MoveFirst
        cboRtUtilizada.Clear
        Do While Not .EOF
            If Not IsNull(!rt) Then cboRtUtilizada.AddItem !rt & " - " & !titulo
            .MoveNext
        Loop
    End If
    .Close
    End With
    Set rstCombo = Nothing
    
    If Not IsNull(Adodc1.Recordset.Fields("RT")) Then cboRtUtilizada = Adodc1.Recordset.Fields("RT")

End Sub

Private Sub chkCancelada_Click()

    If chkCancelada = Checked Then
        If Not cPlanejamento Then
            MsgBox "Você não tem permissão para alterar este marcador."
            chkCancelada = Unchecked
            Exit Sub
        Else
            If Me.FECHA <> "" Then
                MsgBox "ODS já esta concluida. Não pode ser cancelada."
                chkCancelada = Unchecked
                Exit Sub
            End If
        End If
        'If MsgBox("Esta operação não podera ser desfeita." & _
        vbCrLf & "Deseja realmente cancelar esta ODS?", vbYesNo, "Pergunta") = vbYes Then
            
    End If

End Sub

Private Sub chkIndisponivel_Click()

    If chkIndisponivel = Checked Then
        If Not cPlanejamento Then
            MsgBox "Você não tem permissão para alterar este marcador."
            chkIndisponivel = Unchecked
            Exit Sub
        End If
    End If

End Sub

Private Sub Classificacao_LostFocus()
On Error GoTo Errado
    Dim i As Integer
    lOk = False
    
    For i = 0 To Classificacao.ListCount - 1
        If Classificacao.List(i) = Classificacao.Text Then
            lOk = True
            Exit For
        End If
    Next i
    
    If Not lOk Then
        Classificacao.Text = ""
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub cmbCliente_LostFocus()
On Error GoTo Errado
    Dim i As Integer
    lOk = False
    
    For i = 0 To cmbCliente.ListCount - 1
        If cmbCliente.List(i) = cmbCliente.Text Then
            lOk = True
            Exit For
        End If
    Next i
    
    If Not lOk Then
        cmbCliente.Text = ""
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub cmbClienteEMAE_DropDown()
On Error GoTo Errado

    AdodcF3.ConnectionString = cStringConnect

    AdodcF3.RecordSource = "SELECT * FROM PEDS ORDER BY PEDS,PEDS1"
    AdodcF3.Refresh
    cmbClienteEMAE.Clear
    Do While Not AdodcF3.Recordset.EOF
        cmbClienteEMAE.AddItem AdodcF3.Recordset.Fields("PEDS")
        AdodcF3.Recordset.MoveNext
    Loop

    cmbClienteEMAE = "" & Adodc1.Recordset.Fields("PEDS")


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cmbClienteEMAE_LostFocus()
On Error GoTo Errado
'    Dim i As Integer
'    lOk = False
'
'    For i = 0 To cmbClienteEMAE.ListCount - 1
'        If cmbClienteEMAE.List(i) = cmbClienteEMAE.Text Then
'            lOk = True
'            Exit For
'        End If
'    Next i
'
'    If Not lOk Then
'        cmbClienteEMAE.Text = ""
'    End If
'

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub cmbEstrutura_DropDown()
On Error GoTo Errado

    AdodcF3.ConnectionString = cStringConnect
    AdodcF3.RecordSource = "SELECT * FROM USINA ORDER BY USINA"
    AdodcF3.Refresh

    cmbEstrutura.Clear
    Do While Not AdodcF3.Recordset.EOF
        cmbEstrutura.AddItem AdodcF3.Recordset.Fields("USINA")
        AdodcF3.Recordset.MoveNext
    Loop

    cmbEstrutura = "" & Adodc1.Recordset.Fields("USINA")

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub cmbEstrutura_LostFocus()
On Error GoTo Errado
'    Dim i As Integer
'    lOk = False
'
'    For i = 0 To cmbEstrutura.ListCount - 1
'        If cmbEstrutura.List(i) = cmbEstrutura.Text Then
'            lOk = True
'            Exit For
'        End If
'    Next i
'
'    If Not lOk Then
'        cmbEstrutura.Text = ""
'    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub cmbInformacao_DropDown()
On Error GoTo Errado

    AdodcF3.ConnectionString = cStringConnect
    AdodcF3.RecordSource = "SELECT * FROM PessoalQQ"
    AdodcF3.Refresh

    cmbInformacao.Clear
    Do While Not AdodcF3.Recordset.EOF
        cmbInformacao.AddItem AdodcF3.Recordset.Fields("Nome")
        AdodcF3.Recordset.MoveNext
    Loop

    'cmbInformacao = "" & Adodc1.Recordset.Fields("Nome")


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnVerAlt_Click()
On Error GoTo Err_Sub
Dim objObjeto As Object

        With frmODSAlt
        
            For Each objObjeto In .Controls
                If objObjeto.Tag = "invisivel" Then objObjeto.Visible = False
            Next
            
            .Label1(0).Top = .Label1(2).Top
            .DataGrid1.Height = 4095
            .DataGrid1.Top = .Label1(0).Top - .Label1(0).Height
            .Show vbModal, Me
            
        End With
        
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub



Private Sub Command1_Click()
On Error GoTo Errado
Dim rst As New ADODB.Recordset

    If cnnFom.State = adStateClosed Then
        estado = True
        cnnFom.Open
    Else
        estado = False
    End If
    
    rst.Open "select * from TAB_VW_TRANSFERENCIA where n_fom=" & Adodc1.Recordset.Fields("NFOM"), cnnFom, adOpenStatic, adLockReadOnly

    With rst
        Adodc1.Recordset.Fields("DESC1").Value = !equipamento.Value & " - " & !textdescricao_ev.Value
        Adodc1.Recordset.Fields("IMPACTANTE").Value = !impactante
        Adodc1.Recordset.Fields("RT").Value = !rt
        Adodc1.Recordset.Fields("RELATÓRIO") = !textdisposicao
        Adodc1.Recordset.Fields("EXECUTANTE") = !FuncExec
    End With
    
    rst.Close
    If estado Then cnnFom.Close
    
    MsgBox "Informações contidas no FOM/OS sincronizadas com sucesso."

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub DataGrid1_OnAddNew()
    Dim n As Integer
    
        Adodc2.Recordset.Fields("CONCLUIDO").Value = Date
        Adodc2.Recordset.Fields("ODS").Value = Val(cODS)
        Adodc2.Recordset.Fields("RESP_PN").Value = cNomeUsuario
        Adodc2.Recordset.Update
        n = Adodc2.Recordset.AbsolutePosition
        Adodc2.Refresh
        Adodc2.Recordset.AbsolutePosition = n
    
End Sub

Private Sub DataGrid2_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Err_Sub
    If (Adodc8.Recordset.RecordCount = 0) And (cOperacao <> "Visualizar") Then
        Adodc8.Recordset.AddNew
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub Desc_Servico_LostFocus()
On Error GoTo Err_Sub
    Desc_Servico.Text = UCase(Desc_Servico.Text)
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub


Private Sub dgCompras_DblClick()
On Error GoTo Err_Sub
    Dim cCod As String
    
    If cOperacao = "Visualizar" Then
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        cCod = Adodc3.Recordset.Fields("PROCESSO").Value
        
        frmComprasVisual.Adodc1.Recordset.Find "PROCESSO = " & cCod, , , 1
        frmComprasVisual.Show vbModal, Me
        
        Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub dgContratos_DblClick()
On Error GoTo Err_Sub
    Dim cCod As String
    
    If cOperacao = "Visualizar" Then
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        cCod = Adodc4.Recordset.Fields("PROCESSO").Value
        
        frmContratosVisual.Adodc1.Recordset.Find "PROCESSO = " & cCod, , , 1
        frmContratosVisual.Show vbModal, Me
        
        Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub dgItens_AfterColEdit(ByVal ColIndex As Integer)
On Error GoTo Err_Sub
    'Colunas
    '0-Ativ.; 1-Descrição; 2-Resp.; 3-Prev. Início; 4-Prev. Término
    '5-Conclusão; 6-Duração; 7-Obs
    
    If ColIndex <> 6 Then
        dgItens.Columns(6).Value = DateDiff("d", dgItens.Columns(3).Value, dgItens.Columns(4).Value) + 1
    Else
        dgItens.Columns(4).Value = CDate(dgItens.Columns(3).Value) + Val(dgItens.Columns(6).Value)
    End If
    
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub dgItens_ButtonClick(ByVal ColIndex As Integer)
On Error GoTo Err_Sub
    If cOperacao <> "Visualizar" Then
        frmF3.lblTabela.Caption = "CEM - Pessoal"
        frmF3.chkAjustar.Value = 1
        If Not IsNull(Adodc1.Recordset.Fields("ARQUIVO").Value) Then
            frmF3.edProcura.Text = Adodc1.Recordset.Fields("ARQUIVO").Value
        End If
        frmF3.Adodc1.RecordSource = "SELECT SIGLA, NOME, CARGO FROM PESSOAL WHERE [SAÍDA] IS NULL  ORDER BY NOME"
        frmF3.Adodc1.Refresh
        
        frmF3.Show vbModal, Me
        If lOk Then
            AdoItens.Recordset.Fields("RESP PN").Value = cRetorno1
        End If
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub dgItens_Click()
On Error GoTo Err_Sub
    'O evento OnAddNew não funciona p/ o 1o. item...
    If cOperacao <> "Visualizar" Then
        If AdoItens.Recordset.RecordCount = 0 Then
            AdoItens.Recordset.AddNew
            dgItens_OnAddNew
        End If
    End If
    
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub dgItens_OnAddNew()
On Error GoTo Err_Sub
    AdoItens.Recordset.Fields("ODS") = Adodc1.Recordset.Fields("ODS")
    
    dgItens.Columns(0) = AdoItens.Recordset.RecordCount
    'dgItens.Columns(2) = cUsuario
    dgItens.Columns(3) = Adodc1.Recordset.Fields("PROGR INÍCIO").Value
    dgItens.Columns(4) = Adodc1.Recordset.Fields("PFECH").Value
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub


Private Sub edDescEquipamento_DblClick()

    frmDetalheEquipamentoOds.Show vbModal, Me

End Sub

Private Sub FECHA_Validate(Cancel As Boolean)

    If Me.FECHA <> "" Then
        If txtTurmasPendentes <> "" Then
            MsgBox "Verifique todas as atividades de planejamento antes de concluir a ODS."
            Me.FECHA = ""
        End If
    End If

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo Err_Sub
    Select Case KeyAscii
        Case vbKeyEscape
            btnSair_Click
    End Select
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub Form_Load()
On Error GoTo Err_Sub
    
    ControlaCampos Me
          
    btnPrimeiroRegAtiv.Enabled = True
    btnVoltaRegAtiv.Enabled = True
    btnAvancaRegAtiv.Enabled = True
    btnUltimoRegAtiv.Enabled = True
    btnVerAlt.Enabled = True
    btnOrdemServico.Enabled = True
    btnGuiaEntrega.Enabled = True
    btnEnviarGuia.Enabled = True
    btnGuiaComAtividades.Enabled = True
    btnVisualizar.Enabled = True
    btnAlterarOds.Enabled = cPlanejamento
    btnAlterarOds.Visible = (cOperacao = "Visualizar")
    
    'botões de informações e anexos
    btnAlterar.Enabled = True
    btnNovoReg.Enabled = True
    btnExcluirDiario.Enabled = True
    btnAnexar.Enabled = True
    btnExcluir.Enabled = True
    
    Me.SSTab1.Tab = 0
    'Traz o objeto p/ frente, assim como o bring to front
    Calendar1.ZOrder
    
    Adodc2.ConnectionString = cStringConnect
'    Adodc3.ConnectionString = cStringConnect
    Adodc4.ConnectionString = cStringConnect
    Adodc8.ConnectionString = cStringConnect
    Adodc9.ConnectionString = cStringConnect
    adodcPlanejamento.ConnectionString = cStringConnect
    adodcSubOds.ConnectionString = cStringConnect
    Adodc9.RecordSource = "Select SIGLA, SETOR From PESSOAL WHERE [SAÍDA] IS NULL Order By SIGLA"
    Adodc9.Refresh
       
    'Acerto o atividades
    AdoItens.ConnectionString = cStringConnect
    
    'Tem que ser nessa ordem devido ao Adodc1_MoveComplete
    Adodc1.ConnectionString = cStringConnect
    
    If cOperacao <> "Incluir" Then
    
        If strFormulario = "frmFomVisual" Then
            Adodc1.RecordSource = "SELECT * FROM ODS WHERE ODS=" & frmFomVisual.Adodc1.Recordset!n_ods
        Else
            Adodc1.RecordSource = "SELECT * FROM ODS WHERE ODS=" & rstOds!ODS
        End If
        
        frmPlanejamento.Visible = True
        Adodc1.Refresh
        AcertaPlanejamento
    Else
        Adodc1.RecordSource = "SELECT * FROM ODS WHERE ODS=3000"
        Adodc1.Refresh
    End If
    
    Adodc1.Enabled = (cOperacao = "Visualizar")
        
    lblOperacao.Caption = "Operação atual : " & cOperacao
    
    'Acerto os botões
    'Sempre habilitado mesmo na visualização
    btnAbrirDoc.Enabled = True
    
    If cOperacao = "Incluir" Then
        Adodc1.Recordset.AddNew
        Adodc1.Recordset.Fields("CLIENTE") = "EMAE"
        Adodc1.Recordset.Fields("PEDD") = Date
        Adodc1.Recordset.Fields("DESTAQUE") = False
        Adodc1.Recordset.Fields("INDISPONIVEL") = False
        Adodc1.Recordset.Fields("relemitido") = False
        Adodc1.Recordset.Fields("aceita") = False
        Adodc1.Recordset.Fields("recusada") = False
        Adodc1.Recordset.Fields("AGUARDERELATORIO") = False
        btnOrdemServico.Visible = False
        btnGuiaEntrega.Visible = False
        btnEnviarGuia.Visible = False
        Me.PFECH.Tag = ""
    Else
        VerGuias
    End If
    
    'Considerações gerais
    'Fiz assim pq ficou um pouco + rápido que criar vários adodc p/ cada combo
    
    If (cOperacao = "Incluir") Or (cOperacao = "Alterar") Then
        AdodcF3.ConnectionString = cStringConnect
        
        cmbTitular = "" & Adodc1.Recordset.Fields("ARQUIVO").Value
        
        btnEnviarGuia.Visible = False
    
    End If
    
    If (cOperacao = "Alterar") Then
        strPFechaFinal = Format(PFECH, "######")
    End If
    
    If Not IsNull(Me.Cod) Then
        Me.edProcura = Me.Cod
    End If
    
  '*************************************************************************************
   'Colocado aqui para resolver defeito do erro 91
        If AdoItens.RecordSource = "" Then
            cSQL = "SELECT * FROM ODS_ITENS WHERE ODS=" & cODS & " ORDER BY ATIVIDADE"
            AdoItens.RecordSource = cSQL
            AdoItens.Refresh
        End If
   '************************************************************************************
    'bloqueio os controles exclusivos do planejamento
    If Not cPlanejamento Then
        With Me
            .FECHA.Locked = True
            .PFECH.Locked = True
            .btnF3PrevTermino.Enabled = False
            .btnF3Conclusão.Enabled = False
            .chkCancelada.Enabled = False
            .chkIndisponivel = False
            .txtPrevisaoHH.Locked = True
            .txtHHUtilizadas.Locked = True
            .cmbTitular.Locked = True
        End With
    End If
    
    If (Me.cmbEstrutura = "UHB") And (Me.cmbClienteEMAE = "OPH") Then
        If Mid(edPedido, 1, 2) = "OS" Then lblFom.Caption = "OS Nº:-" Else lblFom.Caption = "FOM Nº:-"
        Me.lblFom.Visible = True
        Me.txtFom.Visible = True
    End If
    
    Me.btnOk.Visible = Not (cOperacao = "Visualizar")
'    Me.lblComprasMens.Visible = (cOperacao = "Visualizar")
    Me.lblContratosMens.Visible = (cOperacao = "Visualizar")
    Me.Left = frmOdsVisual.Left + 150
    Me.Top = frmOdsVisual.Top + 1200
                   
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo Errado

    If rstVerGuias.State = adStateOpen Then rstVerGuias.Close
'    'Registra o evento
'    DataAtual = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
'    cnn.Execute "insert into LogEventos(Formulario,Operacao,Numero,Data,Hora,Usuario,Evento) values('" & Me.Name & _
'                    "','" & cOperacao & "','" & Adodc1.Recordset!ODS & "','" & DataAtual & "','" & Time & "'" & _
'                    ",'" & cNomeUsuario & "', 'Saiu')"

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Prioridade_LostFocus()
On Error GoTo Errado
    Dim i As Integer
    lOk = False
    
    For i = 0 To Prioridade.ListCount - 1
        If Prioridade.List(i) = Prioridade.Text Then
            lOk = True
            Exit For
        End If
    Next i
    
    If Not lOk Then
        Prioridade.Text = ""
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub Relatorio_LostFocus()
On Error GoTo Err_Sub
    Relatorio.Text = UCase(Relatorio.Text)
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub Situacao_LostFocus()
On Error GoTo Err_Sub
    Situacao.Text = UCase(Situacao.Text)
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub
Function FormataData(DATA) As String
On Error GoTo Err_FormataData_Click
    If Not IsNull(DATA) Then
        FormataData = CStr(Day(DATA)) & "/" & CStr(Month(DATA)) & "/" & Mid(CStr(Year(DATA)), 3, 2)
    End If
Exit_FormataData_Click:
    Exit Function

Err_FormataData_Click:
    MsgBox Err.Description
    Resume Exit_FormataData_Click
    
End Function


Private Sub SSTab1_Click(PreviousTab As Integer)

Dim cSQL As String
    Dim i As Integer
    Dim nFundoFixo As Single
    Dim nPedagios As Single
    Dim nEstacionamento As Single
    Dim nPC As Single
    Dim nOutrosCom As Single
    Dim nConvite As Single
    Dim nTomadaPrc As Single
    Dim nConcorrencia As Single
    Dim nHotel As Single
    Dim nOutrosCon As Single
    Dim nTotENG As Single
    Dim nValENG As Single
    Dim nTotMEC As Single
    Dim nValMEC As Single
    Dim nTotELE As Single
    Dim nValELE As Single
    Dim nTotIA As Single
    Dim nValIA As Single
    Dim nTotOutrosArea As Single
    Dim nValOutrosArea As Single
    Dim nValorHoras As Single
    Dim nTotHoras As Single
    Dim nDiarias As Single
    Dim nTaxi As Single
    Dim nQuilometragem As Single
    Dim nOutrasDiarias As Single
    Dim nOutros As Single
    
    Dim nTotValorCompras As Single
    Dim nTotValorContratos As Single
    Dim nTotValorHoras As Single
    Dim nTotValorDiarias As Single
    
    Dim nCusto As Single
    Dim nResultado As Single
    Dim cDado As String
    Dim nValor As Single
On Error GoTo Err_Sub
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
'PIC.Text = "" Or PIC.Text = "" Or
    If SSTab1.Caption = "Planejamento" And _
     PFECH.Text = "" Then
        MsgBox "Desculpe-me, mas antes você deve preencher as datas da ODS"
        Me.SSTab1.Tab = 0
    End If
    
    If SSTab1.Caption = "Planejamento" Then
        
       If AdoItens.RecordSource = "" Then
            cSQL = "SELECT * FROM ODS_ITENS WHERE ODS=" & cODS & " ORDER BY ATIVIDADE"
            AdoItens.RecordSource = cSQL
            AdoItens.Refresh
        End If
        
    End If
    
    If SSTab1.Caption = "Informações" Then
        'Acerto as ações
        cSQL = "Select * from ODS_Diario where ODS = " & cODS & " order by id"
        Adodc2.RecordSource = cSQL
        Adodc2.Refresh
        
        'Acerto o Diário
        If cOperacao <> "Incluir" Then
            edProcura.Text = Adodc1.Recordset.Fields("ODS").Value
        End If
    End If
    
    If (SSTab1.Caption = "Compras") Or (SSTab1.Caption = "Custos") Then
        'Acerto Compras
        cSQL = "SELECT PROCESSO, [DESCRIÇÃO DO ITEM], SOLICITANTE, COMPRADOR, PREÇO, MODALIDADE, [INÍCIO DO PROCESSO], CONCLUSÃO, SITUAÇÃO FROM COMPRAS WHERE ODS=" & cODS & " Order by PROCESSO"
        Adodc3.RecordSource = cSQL
        Adodc3.Refresh
            
        '"Fundo Fixo";"Pedido de Compra";"Itens de Almoxarifado";"Pedágio";
        '"Estacionamento";"CPMF";"Correio";"Conserto de Pneus";"Lavagem de Carros"
        
        nTotValorCompras = 0
        
        If Adodc3.Recordset.RecordCount > 0 Then
            While Not Adodc3.Recordset.EOF
                cDado = UCase("" & Adodc3.Recordset.Fields("MODALIDADE"))
                nValor = 0 & Adodc3.Recordset.Fields("PREÇO")
                
                If cDado = "FUNDO FIXO" Then
                    nFundoFixo = nFundoFixo + nValor
                ElseIf cDado = "PEDÁGIO" Then
                    nPedagios = nPedagios + nValor
                ElseIf cDado = "ESTACIONAMENTO" Then
                    nEstacionamento = nEstacionamento + nValor
                ElseIf Mid(cDado, 1, 6) = "PEDIDO" Then
                    nPC = nPC + nValor
                Else
                    nOutrosCom = nOutrosCom + nValor
                End If
                
                nTotValorCompras = nTotValorCompras + nValor
                Adodc3.Recordset.MoveNext
            Wend
            
            Adodc3.Recordset.MoveFirst
        End If
        
'        If Me.dgCompras.ApproxCount > 0 Then
'            lblTotCompras.Caption = "Total de Compras: " & CStr(Me.dgCompras.ApproxCount)
'        Else
'            lblTotCompras.Caption = "Total de Compras: 0 "
'        End If
'
'        Me.lblValorCompras.Caption = "Valor: " & FormatCurrency(nTotValorCompras)
    End If
        'Acerto a Contratos
    If (SSTab1.Caption = "Contratos/Compras") Or (SSTab1.Caption = "Custos") Then
        cSQL = "SELECT PROCESSO, GESTOR, MODALIDADE, [INÍCIO DO PROCESSO], VALOR, OBJETO FROM [CONTRATOS] WHERE ODS=" & cODS & " Order by PROCESSO"
        Adodc4.RecordSource = cSQL
        Adodc4.Refresh
        
        nTotValorContratos = 0
        
        If Adodc4.Recordset.RecordCount > 0 Then
            While Not Adodc4.Recordset.EOF
                cDado = UCase("" & Adodc4.Recordset.Fields("MODALIDADE"))
                nValor = 0 & Adodc4.Recordset.Fields("VALOR")
                
                If cDado = "CONVITE" Then
                    nConvite = nConvite + nValor
                ElseIf cDado = "TOMADA DE PREÇOS" Then
                    nTomadaPrc = nTomadaPrc + nValor
                ElseIf cDado = "ESTACIONAMENTO" Then
                    nConcorrencia = nConcorrencia + nValor
                ElseIf cDado = "HOTEL" Then
                    nHotel = nHotel + nValor
                Else
                    nOutrosCon = nOutrosCon + nValor
                End If
                
                nTotValorContratos = nTotValorContratos + nValor
                Adodc4.Recordset.MoveNext
            Wend
            
            Adodc4.Recordset.MoveFirst
        End If
        
'        Me.lblConvite.Caption = "Convite: " & FormatCurrency(nConvite)
'        Me.lblTomadaPrc.Caption = "Tomada de Preços: " & FormatCurrency(nTomadaPrc)
'        Me.lblConcorrencia.Caption = "Concorrência: " & FormatCurrency(nConcorrencia)
'        Me.lblHotel.Caption = "Hotel: " & FormatCurrency(nHotel)
'
'        Me.lblTotContratosGeral.Caption = "Valor: " & FormatCurrency(nTotValorContratos)
        
        If Me.dgContratos.ApproxCount > 0 Then
            lblTotContratos.Caption = "Total de Contratos: " & CStr(Me.dgContratos.ApproxCount)
        Else
            lblTotContratos.Caption = "Total de Contratos: 0 "
        End If
        
        Me.lblValorContratos.Caption = "Valor: " & FormatCurrency(nTotValorContratos)
    End If
    
    If SSTab1.Caption = "Anexos" Then
        'Acerto os documentos relacionados a ODS
        cSQL = "SELECT * FROM ODS_DOCUMENTOS WHERE ODS=" & cODS & " order by id"
    
        Adodc8.RecordSource = cSQL
        Adodc8.Refresh
    End If
    
    If SSTab1.Caption = "Sub-ODS's" Then
        'Acerto os documentos relacionados a ODS
        cSQL = "SELECT * FROM ODS WHERE ODS_Principal=" & cODS & " order by ODS_Principal"
    
        adodcSubOds.RecordSource = cSQL
        adodcSubOds.Refresh
    End If
    
    
Exit_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado provavelmente falta preenchimento de campos obrigatórios" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Function VerGuias()

    With rstVerGuias
    
        If .State = adStateOpen Then .Close
        
        .Open "Select * from relatorioods where ods=" & Adodc1.Recordset.Fields("ODS") & " order by data", cnn, adOpenStatic, adLockReadOnly
        If Not .EOF Then
            btnGuiaEntrega.Visible = True
            .MoveLast
        Else
           btnGuiaEntrega.Visible = False
        End If
    
    End With
    
    If Adodc1.Recordset.Fields("relemitido") Then btnEnviarGuia.Visible = False
    
End Function
Private Sub AcertaPlanejamento()
On Error GoTo Errado
    Dim rst As New ADODB.Recordset
    Dim str As String
    Dim strTurmas As String
    Dim Pendente As Boolean

    str = "from PlanejamentoODS where numODS=" & Adodc1.Recordset!ODS
    
    'acerta grid
    adodcPlanejamento.RecordSource = "select * " & str
    adodcPlanejamento.Refresh
    
    If Not adodcPlanejamento.Recordset.EOF Then
        adodcPlanejamento.Recordset.MoveLast
        If cOperacao <> "Visualizar" Then
            btnPlanejamento(0).Enabled = True
            btnPlanejamento(2).Enabled = True
        End If
    End If
    
    'acerta total planejado
    rst.Open "Select sum(HH_Planejado) " & str, cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then txtPrevisaoHH.Text = rst(0) Else txtPrevisaoHH.Text = 0
    rst.Close
    
    'acerta total real
    rst.Open "Select sum(HH_Utilizado) " & str, cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then txtHHUtilizadas.Text = rst(0) Else txtHHUtilizadas.Text = 0
    rst.Close
    
    'acerta turmas envolvidas
    strTurmas = ""
    rst.Open "select distinct Turma " & str, cnn, adOpenStatic, adLockReadOnly
    If Not rst.EOF Then
        rst.MoveFirst
        Do While Not rst.EOF
            strTurmas = strTurmas & rst!Turma & "/"
            rst.MoveNext
        Loop
    End If
    rst.Close
    txtTurmasEnvolvidas = strTurmas
    
    'acerta turmas pedentes
    strTurmas = ""
    rst.Open "select distinct Turma " & str & " and Data_Conclusao is null", cnn, adOpenStatic, adLockReadOnly
    If Not rst.EOF Then
        rst.MoveFirst
        Do While Not rst.EOF
            strTurmas = strTurmas & rst!Turma & "/"
            rst.MoveNext
        Loop
    End If
    rst.Close
    txtTurmasPendentes = strTurmas

    'acerta previsão termino ods
    rst.Open "select max(Prev_Termino) " & str, cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then PFECH.Text = rst(0)
    rst.Close
    
    'acerta conclusão ods
    rst.Open "select * " & str & " and Data_conclusao is null", cnn, adOpenStatic, adLockReadOnly
        If rst.RecordCount > 0 Then Pendente = True Else Pendente = False
    rst.Close
    
    If Not Pendente Then
        rst.Open "select Max(Data_Conclusao) " & str, cnn, adOpenStatic, adLockReadOnly
        If Not IsNull(rst(0)) Then FECHA = rst(0)
        rst.Close
    Else
        FECHA = ""
    End If
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

