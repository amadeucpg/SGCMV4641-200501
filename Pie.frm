VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmPie 
   Caption         =   "Pedido para Impedimento de Equipamento"
   ClientHeight    =   8775
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10905
   Icon            =   "Pie.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8775
   ScaleWidth      =   10905
   StartUpPosition =   3  'Windows Default
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   375
      Left            =   1320
      Top             =   8400
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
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
      RecordSource    =   "PIE"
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
      Height          =   8055
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   10695
      _ExtentX        =   18865
      _ExtentY        =   14208
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Dados do PIE"
      TabPicture(0)   =   "Pie.frx":08CA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label3"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame4"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Text1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Text2"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text3"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Frame7"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Frame8"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).ControlCount=   10
      TabCaption(1)   =   "Dados da aprovação"
      TabPicture(1)   =   "Pie.frx":08E6
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame9"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Frame10"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).ControlCount=   2
      Begin VB.Frame Frame10 
         Caption         =   "Aprovação"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   -74880
         TabIndex        =   73
         Top             =   2940
         Width           =   10455
         Begin VB.TextBox Text37 
            DataField       =   "Aprovador"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            TabIndex        =   78
            Top             =   480
            Width           =   5295
         End
         Begin VB.TextBox Text36 
            Height          =   285
            Left            =   5520
            TabIndex        =   77
            Top             =   480
            Width           =   855
         End
         Begin VB.TextBox Text35 
            DataField       =   "TelefoneAprovador"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   6480
            TabIndex        =   76
            Top             =   480
            Width           =   855
         End
         Begin VB.TextBox Text34 
            DataField       =   "OrgaoAprovador"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7560
            TabIndex        =   75
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox Text33 
            DataField       =   "DataAprovacao"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   9000
            TabIndex        =   74
            Top             =   480
            Width           =   1335
         End
         Begin VB.Label Label37 
            AutoSize        =   -1  'True
            Caption         =   "Nome"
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
            TabIndex        =   83
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label36 
            Caption         =   "Registro:"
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
            Left            =   5520
            TabIndex        =   82
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label35 
            Caption         =   "Telefone:"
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
            Left            =   6480
            TabIndex        =   81
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label34 
            Caption         =   "Orgão:"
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
            Left            =   7560
            TabIndex        =   80
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label33 
            Caption         =   "Data:"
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
            Left            =   9000
            TabIndex        =   79
            Top             =   240
            Width           =   495
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Outros dispositivos impedidos de manobrar - condição de isolamento do equipamento."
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
         Left            =   -74880
         TabIndex        =   60
         Top             =   660
         Width           =   10455
         Begin VB.TextBox Text32 
            DataField       =   "OutrosA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   5400
            TabIndex        =   66
            Top             =   435
            Width           =   4935
         End
         Begin VB.TextBox Text31 
            DataField       =   "SeccionadorasAbertasA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            TabIndex        =   65
            Top             =   1395
            Width           =   5175
         End
         Begin VB.TextBox Text30 
            DataField       =   "DisjuntoresAfastadosA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            TabIndex        =   64
            Top             =   915
            Width           =   5175
         End
         Begin VB.TextBox Text29 
            DataField       =   "DisjuntoresDesligadosA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            TabIndex        =   63
            Top             =   435
            Width           =   5175
         End
         Begin VB.TextBox Text28 
            DataField       =   "AterramentoA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   5400
            TabIndex        =   62
            Top             =   915
            Width           =   4935
         End
         Begin VB.TextBox Text27 
            DataField       =   "ObservacoesA"
            DataSource      =   "Adodc1"
            Height          =   645
            Left            =   5400
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   61
            Top             =   1395
            Width           =   4935
         End
         Begin VB.Label Label32 
            AutoSize        =   -1  'True
            Caption         =   "Outros:"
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
            Left            =   5400
            TabIndex        =   72
            Top             =   240
            Width           =   630
         End
         Begin VB.Label Label31 
            AutoSize        =   -1  'True
            Caption         =   "Seccionadoras abertas:"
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
            TabIndex        =   71
            Top             =   1200
            Width           =   2025
         End
         Begin VB.Label Label30 
            AutoSize        =   -1  'True
            Caption         =   "Disjuntores afastados:"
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
            TabIndex        =   70
            Top             =   720
            Width           =   1905
         End
         Begin VB.Label Label29 
            AutoSize        =   -1  'True
            Caption         =   "Disjuntores desligados:"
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
            TabIndex        =   69
            Top             =   240
            Width           =   1980
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            Caption         =   "Aterramento:"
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
            Left            =   5400
            TabIndex        =   68
            Top             =   720
            Width           =   1095
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            Caption         =   "Observações:"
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
            Left            =   5400
            TabIndex        =   67
            Top             =   1200
            Width           =   1170
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Emitente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   120
         TabIndex        =   50
         Top             =   7140
         Width           =   10455
         Begin VB.TextBox Text23 
            Height          =   285
            Left            =   5520
            TabIndex        =   88
            Top             =   480
            Width           =   855
         End
         Begin VB.TextBox Text26 
            DataField       =   "Data"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   9000
            TabIndex        =   58
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox Text25 
            DataField       =   "OrgaoEmitente"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7560
            TabIndex        =   56
            Top             =   480
            Width           =   1335
         End
         Begin VB.TextBox Text24 
            DataField       =   "TelefoneEmitente"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   6480
            TabIndex        =   54
            Top             =   480
            Width           =   855
         End
         Begin VB.TextBox Text22 
            DataField       =   "Emitente"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            TabIndex        =   52
            Top             =   480
            Width           =   5295
         End
         Begin VB.Label Label26 
            Caption         =   "Data:"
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
            Left            =   9000
            TabIndex        =   59
            Top             =   240
            Width           =   495
         End
         Begin VB.Label Label25 
            Caption         =   "Orgão:"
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
            Left            =   7560
            TabIndex        =   57
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label24 
            Caption         =   "Telefone:"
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
            Left            =   6480
            TabIndex        =   55
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label23 
            Caption         =   "Registro:"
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
            Left            =   5520
            TabIndex        =   53
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            Caption         =   "Nome"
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
            TabIndex        =   51
            Top             =   240
            Width           =   495
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Dispositivos impedidos de manobrar - condição de isolamento do equipamento."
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
         Left            =   120
         TabIndex        =   37
         Top             =   4860
         Width           =   10455
         Begin VB.TextBox Text21 
            DataField       =   "ObservacoesE"
            DataSource      =   "Adodc1"
            Height          =   645
            Left            =   5400
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   48
            Top             =   1395
            Width           =   4935
         End
         Begin VB.TextBox Text20 
            DataField       =   "AterramentoE"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   5400
            TabIndex        =   46
            Top             =   915
            Width           =   4935
         End
         Begin VB.TextBox Text16 
            DataField       =   "DisjuntoresDesligadosE"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            TabIndex        =   41
            Top             =   435
            Width           =   5175
         End
         Begin VB.TextBox Text17 
            DataField       =   "DisjuntoresAfastadosE"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            TabIndex        =   40
            Top             =   915
            Width           =   5175
         End
         Begin VB.TextBox Text18 
            DataField       =   "SeccionadorasAbertasE"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   120
            TabIndex        =   39
            Top             =   1395
            Width           =   5175
         End
         Begin VB.TextBox Text19 
            DataField       =   "SeccionadorasAbertasE"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   5400
            TabIndex        =   38
            Top             =   435
            Width           =   4935
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            Caption         =   "Observações:"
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
            Left            =   5400
            TabIndex        =   49
            Top             =   1200
            Width           =   1170
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            Caption         =   "Aterramento:"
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
            Left            =   5400
            TabIndex        =   47
            Top             =   720
            Width           =   1095
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "Disjuntores desligados:"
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
            TabIndex        =   45
            Top             =   240
            Width           =   1980
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            Caption         =   "Disjuntores afastados:"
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
            TabIndex        =   44
            Top             =   720
            Width           =   1905
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "Seccionadoras abertas:"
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
            TabIndex        =   43
            Top             =   1200
            Width           =   2025
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            Caption         =   "Outros:"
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
            Left            =   5400
            TabIndex        =   42
            Top             =   240
            Width           =   630
         End
      End
      Begin VB.TextBox Text3 
         DataField       =   "Servico"
         DataSource      =   "Adodc1"
         Height          =   525
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   35
         Top             =   4335
         Width           =   10455
      End
      Begin VB.TextBox Text2 
         DataField       =   "Equipamento"
         DataSource      =   "Adodc1"
         Height          =   525
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   33
         Top             =   3615
         Width           =   10455
      End
      Begin VB.TextBox Text1 
         DataField       =   "DisponibilidadeEmergencia"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   120
         TabIndex        =   31
         Top             =   3135
         Width           =   10455
      End
      Begin VB.Frame Frame4 
         Caption         =   "Aprovado"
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
         Left            =   5400
         TabIndex        =   16
         Top             =   420
         Width           =   5055
         Begin VB.TextBox Text39 
            DataField       =   "AprovadoDuracao"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   960
            TabIndex        =   86
            Top             =   2040
            Width           =   3975
         End
         Begin VB.Frame Frame5 
            Caption         =   "Término"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   855
            Left            =   120
            TabIndex        =   24
            Top             =   1095
            Width           =   4815
            Begin VB.TextBox Text10 
               DataField       =   "AprovadoTerminoHorario"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   120
               TabIndex        =   27
               Top             =   480
               Width           =   855
            End
            Begin VB.TextBox Text11 
               DataField       =   "AprovadoTerminoData"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   1080
               TabIndex        =   26
               Top             =   480
               Width           =   1335
            End
            Begin VB.TextBox Text12 
               DataField       =   "AprovadoTerminoDiaSemana"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   2640
               TabIndex        =   25
               Top             =   480
               Width           =   2055
            End
            Begin VB.Label Label10 
               Caption         =   "Horário:"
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
               Left            =   120
               TabIndex        =   30
               Top             =   240
               Width           =   615
            End
            Begin VB.Label Label11 
               Caption         =   "Data:"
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
               Left            =   1080
               TabIndex        =   29
               Top             =   240
               Width           =   495
            End
            Begin VB.Label Label12 
               Caption         =   "Dia da semana:"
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
               Left            =   2640
               TabIndex        =   28
               Top             =   240
               Width           =   1455
            End
         End
         Begin VB.Frame Frame6 
            Caption         =   "Início"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   855
            Left            =   120
            TabIndex        =   17
            Top             =   240
            Width           =   4815
            Begin VB.TextBox Text13 
               DataField       =   "AprovadoInicioDiaSemana"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   2640
               TabIndex        =   20
               Top             =   480
               Width           =   2055
            End
            Begin VB.TextBox Text14 
               DataField       =   "AprovadoInicioData"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   1080
               TabIndex        =   19
               Top             =   480
               Width           =   1335
            End
            Begin VB.TextBox Text15 
               DataField       =   "AprovadoInicioHorario"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   120
               TabIndex        =   18
               Top             =   480
               Width           =   855
            End
            Begin VB.Label Label13 
               Caption         =   "Dia da semana:"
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
               Left            =   2640
               TabIndex        =   23
               Top             =   240
               Width           =   1455
            End
            Begin VB.Label Label14 
               Caption         =   "Data:"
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
               Left            =   1080
               TabIndex        =   22
               Top             =   240
               Width           =   495
            End
            Begin VB.Label Label15 
               Caption         =   "Horário:"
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
               Left            =   120
               TabIndex        =   21
               Top             =   240
               Width           =   615
            End
         End
         Begin VB.Label Label39 
            Caption         =   "Duração:"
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
            Left            =   120
            TabIndex        =   87
            Top             =   2040
            Width           =   855
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Proposto"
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
         Left            =   120
         TabIndex        =   1
         Top             =   420
         Width           =   5055
         Begin VB.TextBox Text38 
            DataField       =   "PropostoDuracao"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   960
            TabIndex        =   84
            Top             =   2040
            Width           =   3975
         End
         Begin VB.Frame Frame3 
            Caption         =   "Término"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   855
            Left            =   120
            TabIndex        =   9
            Top             =   1095
            Width           =   4815
            Begin VB.TextBox Text9 
               DataField       =   "PropostoTerminoHorario"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   120
               TabIndex        =   12
               Top             =   480
               Width           =   855
            End
            Begin VB.TextBox Text8 
               DataField       =   "PropostoTerminoData"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   1080
               TabIndex        =   11
               Top             =   480
               Width           =   1335
            End
            Begin VB.TextBox Text7 
               DataField       =   "PropostoTerminoDiaSemana"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   2640
               TabIndex        =   10
               Top             =   480
               Width           =   2055
            End
            Begin VB.Label Label9 
               Caption         =   "Horário:"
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
               Left            =   120
               TabIndex        =   15
               Top             =   240
               Width           =   615
            End
            Begin VB.Label Label8 
               Caption         =   "Data:"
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
               Left            =   1080
               TabIndex        =   14
               Top             =   240
               Width           =   495
            End
            Begin VB.Label Label7 
               Caption         =   "Dia da semana:"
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
               Left            =   2640
               TabIndex        =   13
               Top             =   240
               Width           =   1455
            End
         End
         Begin VB.Frame Frame2 
            Caption         =   "Início"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   855
            Left            =   120
            TabIndex        =   2
            Top             =   240
            Width           =   4815
            Begin VB.TextBox Text6 
               DataField       =   "PropostoInicioDiaSemana"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   2640
               TabIndex        =   5
               Top             =   480
               Width           =   2055
            End
            Begin VB.TextBox Text5 
               DataField       =   "PropostoInicioData"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   1080
               TabIndex        =   4
               Top             =   480
               Width           =   1335
            End
            Begin VB.TextBox Text4 
               DataField       =   "PropostoInicioData"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   120
               TabIndex        =   3
               Top             =   480
               Width           =   855
            End
            Begin VB.Label Label6 
               Caption         =   "Dia da semana:"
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
               Left            =   2640
               TabIndex        =   8
               Top             =   240
               Width           =   1455
            End
            Begin VB.Label Label5 
               Caption         =   "Data:"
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
               Left            =   1080
               TabIndex        =   7
               Top             =   240
               Width           =   495
            End
            Begin VB.Label Label4 
               Caption         =   "Horário:"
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
               Left            =   120
               TabIndex        =   6
               Top             =   240
               Width           =   615
            End
         End
         Begin VB.Label Label38 
            Caption         =   "Duração:"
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
            Left            =   120
            TabIndex        =   85
            Top             =   2040
            Width           =   855
         End
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "Serviço a executar:"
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
         TabIndex        =   36
         Top             =   4140
         Width           =   1665
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Equipamento a ser entregue:"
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
         TabIndex        =   34
         Top             =   3420
         Width           =   2460
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Disponibilidade para operação em caso de emergência:"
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
         TabIndex        =   32
         Top             =   2940
         Width           =   4710
      End
   End
End
Attribute VB_Name = "frmPie"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
