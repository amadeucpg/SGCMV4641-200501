VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmPessoalVisual 
   Caption         =   "Pessoal"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7215
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   5685
      Picture         =   "PessoalVisual.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   52
      ToolTipText     =   "Ajuda"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   3855
      Picture         =   "PessoalVisual.frx":0172
      Style           =   1  'Graphical
      TabIndex        =   51
      ToolTipText     =   "Cancela"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   3480
      Picture         =   "PessoalVisual.frx":0274
      Style           =   1  'Graphical
      TabIndex        =   50
      ToolTipText     =   "Sai salvando"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   4215
      Picture         =   "PessoalVisual.frx":0376
      Style           =   1  'Graphical
      TabIndex        =   49
      ToolTipText     =   "Primeiro registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   4575
      Picture         =   "PessoalVisual.frx":0478
      Style           =   1  'Graphical
      TabIndex        =   48
      ToolTipText     =   "Volta um registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   4935
      Picture         =   "PessoalVisual.frx":05EA
      Style           =   1  'Graphical
      TabIndex        =   47
      ToolTipText     =   "Avança registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   5295
      Picture         =   "PessoalVisual.frx":075C
      Style           =   1  'Graphical
      TabIndex        =   46
      ToolTipText     =   "Último registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   6570
      TabIndex        =   44
      Text            =   "1"
      Top             =   6795
      Width           =   735
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   7290
      Picture         =   "PessoalVisual.frx":085E
      Style           =   1  'Graphical
      TabIndex        =   43
      Top             =   6795
      Width           =   375
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6210
      Left            =   105
      TabIndex        =   41
      Top             =   420
      Width           =   11745
      _ExtentX        =   20717
      _ExtentY        =   10954
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   6
      TabHeight       =   520
      TabCaption(0)   =   "Cadastro"
      TabPicture(0)   =   "PessoalVisual.frx":09D0
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "FrameCadastro"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame FrameCadastro 
         BorderStyle     =   0  'None
         Height          =   5700
         Left            =   90
         TabIndex        =   42
         Top             =   420
         Width           =   11640
         Begin VB.TextBox Text8 
            DataField       =   "SAÍDA"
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
            Height          =   285
            Left            =   5625
            TabIndex        =   15
            Top             =   1635
            Width           =   1125
         End
         Begin VB.TextBox Text7 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1905
            TabIndex        =   27
            Top             =   3315
            Width           =   765
         End
         Begin VB.TextBox Text6 
            DataField       =   "bairro"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1920
            TabIndex        =   20
            Tag             =   "1"
            ToolTipText     =   "Digite o bairro"
            Top             =   2400
            Width           =   4230
         End
         Begin VB.TextBox Text5 
            DataField       =   "ESTADO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   10845
            TabIndex        =   22
            Top             =   2400
            Width           =   705
         End
         Begin VB.TextBox Text4 
            DataField       =   "CIDADE"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7410
            TabIndex        =   21
            Top             =   2400
            Width           =   2640
         End
         Begin VB.TextBox Text3 
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   10320
            TabIndex        =   18
            Top             =   2010
            Visible         =   0   'False
            Width           =   1050
         End
         Begin VB.TextBox Text2 
            DataField       =   "CEP"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7365
            TabIndex        =   19
            Top             =   2010
            Width           =   1380
         End
         Begin VB.TextBox Text1 
            DataField       =   "PROMOÇÃO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7155
            TabIndex        =   33
            Top             =   3915
            Width           =   2640
         End
         Begin VB.ComboBox Combo7 
            DataField       =   "CREDENC VEÍCULO"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "PessoalVisual.frx":09EC
            Left            =   7365
            List            =   "PessoalVisual.frx":09FC
            Sorted          =   -1  'True
            TabIndex        =   16
            Top             =   1650
            Visible         =   0   'False
            Width           =   3375
         End
         Begin VB.ComboBox Combo5 
            DataField       =   "FUNÇÃO"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "PessoalVisual.frx":0A32
            Left            =   1905
            List            =   "PessoalVisual.frx":0A96
            Sorted          =   -1  'True
            TabIndex        =   10
            Tag             =   "1"
            Top             =   1230
            Width           =   3105
         End
         Begin VB.CommandButton btnF3Demissao 
            BackColor       =   &H00C0FFFF&
            Caption         =   "F3"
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
            Left            =   5475
            Style           =   1  'Graphical
            TabIndex        =   6
            ToolTipText     =   "Chama tabela"
            Top             =   420
            Width           =   375
         End
         Begin VB.ComboBox Combo4 
            DataField       =   "ALMOÇOF"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "PessoalVisual.frx":0CEC
            Left            =   9825
            List            =   "PessoalVisual.frx":0EA0
            TabIndex        =   26
            Tag             =   "1"
            Top             =   2835
            Width           =   1500
         End
         Begin VB.ComboBox Combo3 
            DataField       =   "ALMOÇOI"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "PessoalVisual.frx":125E
            Left            =   7140
            List            =   "PessoalVisual.frx":1412
            TabIndex        =   25
            Tag             =   "1"
            Top             =   2835
            Width           =   1500
         End
         Begin VB.ComboBox Combo2 
            DataField       =   "HORÁRIOS"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "PessoalVisual.frx":17D0
            Left            =   4440
            List            =   "PessoalVisual.frx":1984
            TabIndex        =   24
            Tag             =   "1"
            Top             =   2835
            Width           =   1500
         End
         Begin VB.ComboBox Combo1 
            DataField       =   "HORÁRIOE"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "PessoalVisual.frx":1D42
            Left            =   1905
            List            =   "PessoalVisual.frx":1EF6
            TabIndex        =   23
            Tag             =   "1"
            Top             =   2835
            Width           =   1500
         End
         Begin VB.TextBox txtREGISTRO 
            DataField       =   "REGISTRO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1905
            TabIndex        =   0
            Top             =   45
            Width           =   1050
         End
         Begin VB.TextBox txtNOME 
            DataField       =   "NOME"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   3975
            TabIndex        =   1
            Tag             =   "1"
            Top             =   15
            Width           =   4845
         End
         Begin VB.TextBox txtSIGLA 
            DataField       =   "SIGLA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   9540
            TabIndex        =   2
            Tag             =   "1"
            Top             =   -15
            Width           =   975
         End
         Begin VB.TextBox txtADMISSÃO 
            DataField       =   "ADMISSÃO"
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
            Height          =   285
            Left            =   1905
            TabIndex        =   3
            Tag             =   "1"
            Top             =   450
            Width           =   1035
         End
         Begin VB.CheckBox chkAPROPRIAÇÃO 
            DataField       =   "APROPRIAÇÃO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7290
            TabIndex        =   7
            Top             =   405
            Width           =   330
         End
         Begin VB.TextBox txtCARGO 
            DataField       =   "CARGO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1905
            TabIndex        =   8
            Tag             =   "1"
            Top             =   885
            Width           =   3105
         End
         Begin VB.TextBox txtSETOR 
            DataField       =   "SETOR"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7365
            TabIndex        =   9
            Tag             =   "1"
            Top             =   900
            Width           =   1440
         End
         Begin VB.TextBox txtSAÍDA 
            DataField       =   "SAÍDA"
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
            Height          =   285
            Left            =   4380
            TabIndex        =   5
            Top             =   420
            Width           =   1125
         End
         Begin VB.TextBox txtCREDENCVEÍCULO 
            DataField       =   "CREDENC VEÍCULO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1905
            TabIndex        =   14
            Top             =   1590
            Width           =   2925
         End
         Begin VB.TextBox txtENDEREÇO 
            DataField       =   "ENDEREÇO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1905
            TabIndex        =   17
            Tag             =   "1"
            Top             =   1950
            Width           =   4230
         End
         Begin VB.TextBox txtTELEFONE 
            DataField       =   "TELEFONE"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   5325
            TabIndex        =   11
            Top             =   1290
            Width           =   1440
         End
         Begin VB.TextBox txtCELULAR 
            DataField       =   "CELULAR"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7365
            TabIndex        =   12
            Top             =   1260
            Width           =   1440
         End
         Begin VB.TextBox txtRAMALEMAE 
            DataField       =   "RAMALEMAE"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   10035
            TabIndex        =   13
            Top             =   1275
            Width           =   1515
         End
         Begin VB.TextBox txtSALÁRIOBASE 
            DataField       =   "SALÁRIO BASE"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   4440
            TabIndex        =   28
            Tag             =   "1"
            Top             =   3345
            Width           =   1275
         End
         Begin VB.TextBox txtATS 
            DataField       =   "ATS"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1905
            TabIndex        =   31
            Top             =   3720
            Width           =   1275
         End
         Begin VB.TextBox txtGRATIFFUNÇÃO 
            DataField       =   "GRATIF FUNÇÃO"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   4440
            TabIndex        =   32
            Top             =   3780
            Width           =   1305
         End
         Begin VB.TextBox txtCOMPLFUNÇÃO 
            DataField       =   "COMPL FUNÇÃO"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Index           =   0
            Left            =   1905
            TabIndex        =   34
            Top             =   4110
            Width           =   1095
         End
         Begin VB.TextBox txtPERICULOSIDADE 
            DataField       =   "PERICULOSIDADE"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1905
            TabIndex        =   36
            Top             =   4500
            Width           =   1095
         End
         Begin VB.TextBox txtINSALUBRIDADE 
            DataField       =   "INSALUBRIDADE"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   4440
            TabIndex        =   37
            Top             =   4575
            Width           =   1095
         End
         Begin VB.TextBox txtSALÁRIOBRUTO 
            DataField       =   "SALÁRIO BRUTO"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7455
            TabIndex        =   29
            Tag             =   "1"
            Top             =   3420
            Width           =   1290
         End
         Begin VB.TextBox txtSALÁRIOHORA 
            DataField       =   "SALÁRIO HORA"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$ ""#.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   9930
            TabIndex        =   30
            Top             =   3420
            Width           =   1290
         End
         Begin VB.TextBox txtSISTEMADEFOLGA 
            DataField       =   "SISTEMA DE FOLGA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   4440
            TabIndex        =   35
            Top             =   4155
            Width           =   825
         End
         Begin VB.CommandButton btnF3Admissao 
            BackColor       =   &H00C0FFFF&
            Caption         =   "F3"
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
            Left            =   2910
            Style           =   1  'Graphical
            TabIndex        =   4
            ToolTipText     =   "Chama tabela"
            Top             =   450
            Width           =   375
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Validade"
            Height          =   195
            Index           =   36
            Left            =   4950
            TabIndex        =   88
            Top             =   1680
            Width           =   615
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Referência"
            Height          =   195
            Index           =   35
            Left            =   1065
            TabIndex        =   87
            Top             =   3345
            Width           =   780
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Bairro"
            Height          =   195
            Index           =   34
            Left            =   1395
            TabIndex        =   86
            Top             =   2415
            Width           =   405
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Estado"
            Height          =   195
            Index           =   33
            Left            =   10275
            TabIndex        =   85
            Top             =   2415
            Width           =   495
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Cidade"
            Height          =   195
            Index           =   32
            Left            =   6840
            TabIndex        =   84
            Top             =   2415
            Width           =   495
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Compl."
            Height          =   195
            Index           =   31
            Left            =   9825
            TabIndex        =   83
            Top             =   2040
            Visible         =   0   'False
            Width           =   480
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "C.E.P."
            Height          =   195
            Index           =   29
            Left            =   6840
            TabIndex        =   82
            Top             =   2040
            Width           =   450
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Promoção"
            Height          =   195
            Index           =   28
            Left            =   6315
            TabIndex        =   81
            Top             =   3960
            Width           =   720
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Carro"
            Height          =   195
            Index           =   13
            Left            =   6915
            TabIndex        =   80
            Top             =   1650
            Visible         =   0   'False
            Width           =   375
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Registro"
            Height          =   195
            Index           =   30
            Left            =   1230
            TabIndex        =   79
            Top             =   75
            Width           =   585
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nome"
            DataSource      =   "Adodc1"
            Height          =   195
            Index           =   1
            Left            =   3525
            TabIndex        =   78
            Top             =   60
            Width           =   420
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Sigla"
            Height          =   195
            Index           =   2
            Left            =   9165
            TabIndex        =   77
            Top             =   45
            Width           =   345
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Admissão"
            Height          =   195
            Index           =   3
            Left            =   1140
            TabIndex        =   76
            Top             =   495
            Width           =   675
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Apropriação"
            Height          =   195
            Index           =   4
            Left            =   6405
            TabIndex        =   75
            Top             =   450
            Width           =   855
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Cargo"
            Height          =   195
            Index           =   5
            Left            =   1395
            TabIndex        =   74
            Top             =   930
            Width           =   420
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Setor"
            Height          =   195
            Index           =   6
            Left            =   6885
            TabIndex        =   73
            Top             =   945
            Width           =   375
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Função"
            Height          =   195
            Index           =   7
            Left            =   1275
            TabIndex        =   72
            Top             =   1290
            Width           =   540
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Demissão"
            Height          =   195
            Index           =   8
            Left            =   3630
            TabIndex        =   71
            Top             =   465
            Width           =   690
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Credenciamento Veiculo"
            Height          =   195
            Index           =   9
            Left            =   90
            TabIndex        =   70
            Top             =   1620
            Width           =   1725
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Endereço"
            Height          =   195
            Index           =   10
            Left            =   1125
            TabIndex        =   69
            Top             =   1995
            Width           =   690
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Tel."
            Height          =   195
            Index           =   11
            Left            =   5070
            TabIndex        =   68
            Top             =   1305
            Width           =   270
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Celular"
            Height          =   195
            Index           =   12
            Left            =   6840
            TabIndex        =   67
            Top             =   1320
            Width           =   480
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Ramal EMAE"
            Height          =   195
            Index           =   0
            Left            =   9030
            TabIndex        =   66
            Top             =   1305
            Width           =   945
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Hora de Entrada"
            Height          =   195
            Index           =   15
            Left            =   660
            TabIndex        =   65
            Top             =   2835
            Width           =   1170
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Hora Saída"
            Height          =   195
            Index           =   16
            Left            =   3555
            TabIndex        =   64
            Top             =   2835
            Width           =   825
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Início Almoço"
            Height          =   195
            Index           =   17
            Left            =   6105
            TabIndex        =   63
            Top             =   2835
            Width           =   975
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Térm. almoço"
            Height          =   195
            Index           =   18
            Left            =   8820
            TabIndex        =   62
            Top             =   2835
            Width           =   960
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Salário Base"
            Height          =   195
            Index           =   19
            Left            =   3495
            TabIndex        =   61
            Top             =   3375
            Width           =   885
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "ATS:"
            Height          =   255
            Index           =   20
            Left            =   15
            TabIndex        =   60
            Top             =   3765
            Width           =   1815
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Gratificação"
            Height          =   195
            Index           =   21
            Left            =   3525
            TabIndex        =   59
            Top             =   3825
            Width           =   855
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Complemento"
            Height          =   195
            Index           =   22
            Left            =   870
            TabIndex        =   58
            Top             =   4155
            Width           =   960
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Periculosidade"
            Height          =   195
            Index           =   23
            Left            =   795
            TabIndex        =   57
            Top             =   4545
            Width           =   1035
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Insalubridade"
            Height          =   195
            Index           =   24
            Left            =   3435
            TabIndex        =   56
            Top             =   4635
            Width           =   945
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Salário Bruto"
            Height          =   195
            Index           =   25
            Left            =   6510
            TabIndex        =   55
            Top             =   3450
            Width           =   900
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Salário Hora"
            Height          =   195
            Index           =   26
            Left            =   9000
            TabIndex        =   54
            Top             =   3450
            Width           =   870
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Sistema Folga"
            Height          =   195
            Index           =   27
            Left            =   3390
            TabIndex        =   53
            Top             =   4200
            Width           =   990
         End
      End
   End
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "Registro"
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
      Height          =   300
      Left            =   2490
      TabIndex        =   38
      Text            =   "Registro"
      Top             =   0
      Width           =   1695
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   8160
      Top             =   6795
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
   Begin VB.Label Label1 
      Caption         =   "Proc."
      Height          =   375
      Left            =   6090
      TabIndex        =   45
      Top             =   6795
      Width           =   375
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
      Left            =   4440
      TabIndex        =   40
      Top             =   0
      Width           =   8415
   End
   Begin VB.Label Label25 
      Caption         =   "CEM - Registro nº: "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   0
      TabIndex        =   39
      Top             =   0
      Width           =   2460
   End
End
Attribute VB_Name = "frmPessoalVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
    Dim cSQL As String
    
    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        If Not IsNull(Adodc1.Recordset.Fields("Registro").Value) Then    'Caso das Turmas
            edProcura.Text = Adodc1.Recordset.Fields("Registro").Value
        End If
    End If
End Sub

'Private Sub btnF3Admissao_Click()
'    If txtADMISSÃO.Text <> "" Then
'        Calendar1.Value = txtADMISSÃO.Text
'    Else
'        Calendar1.Value = Date
'    End If
'
'    Set oObjeto = txtADMISSÃO
'
'    Calendar1.Visible = True
'    Calendar1.SetFocus
'End Sub

'Private Sub btnF3Demissao_Click()
'    If txtSAÍDA.Text <> "" Then
'        Calendar1.Value = txtSAÍDA.Text
'    Else
'        Calendar1.Value = Date
'    End If
'
'    Set oObjeto = txtSAÍDA
'
'    Calendar1.Visible = True
'    Calendar1.SetFocus
'End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Registro p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.MoveFirst
        Adodc1.Recordset.Find "Registro ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Registro " & edProcura.Text
            
            Adodc1.Recordset.MoveFirst
        End If
    End If
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub btnOk_Click()
    Dim nRec As Integer
    
    If (cOperacao = "Incluir") Or (cOperacao = "Alterar") Then
        If Not Requerido(Me) Then
            Exit Sub
        End If
        
        Adodc1.Recordset.Update
        
        Unload Me
        
        If cOperacao = "Incluir" Then
            Unload frmPessoalLista
            frmPessoalLista.Show
            frmPessoalLista.Adodc1.Recordset.MoveLast
        Else: cOperacao = "Alterar"
            nRec = frmPessoalLista.Adodc1.Recordset.AbsolutePosition - 1
            frmPessoalLista.Adodc1.Recordset.Requery
            frmPessoalLista.Adodc1.Recordset.Move nRec
        End If
    Else
        Unload Me
    End If
End Sub

Private Sub btnPrimeiroReg_Click()
    Adodc1.Recordset.MoveFirst
    If Not IsNull(Adodc1.Recordset.Fields("Registro").Value) Then    'Caso das Turmas
        edProcura.Text = Adodc1.Recordset.Fields("Registro").Value
    End If
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
End Sub


Private Sub btnVoltaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> 1 Then
        Adodc1.Recordset.MovePrevious
        If Not IsNull(Adodc1.Recordset.Fields("Registro").Value) Then    'Caso das Turmas
            edProcura.Text = Adodc1.Recordset.Fields("Registro").Value
        End If
        btnAvancaReg.Enabled = True
    Else
        btnVoltaReg.Enabled = False
    End If
End Sub

Private Sub btnAvancaReg_Click()
    If Adodc1.Recordset.AbsolutePosition <> Adodc1.Recordset.RecordCount Then
        Adodc1.Recordset.MoveNext
        If Not IsNull(Adodc1.Recordset.Fields("Registro").Value) Then    'Caso das Turmas
            edProcura.Text = Adodc1.Recordset.Fields("Registro").Value
        End If
        btnVoltaReg.Enabled = True
    Else
        btnAvancaReg.Enabled = False
    End If
End Sub

Private Sub btnUltimoReg_Click()
    Adodc1.Recordset.MoveLast
    If Not IsNull(Adodc1.Recordset.Fields("Registro").Value) Then    'Caso das Turmas
            edProcura.Text = Adodc1.Recordset.Fields("Registro").Value
        End If
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
End Sub

Private Sub btnSair_Click()
On Error GoTo Err_btnSair_Click
        
    If cOperacao <> "Visualizar" Then
        If MsgBox("Você deseja realmente sair deste formulário e perder as alterações ?", vbOKCancel, "Atenção!") = vbOK Then
            
            Adodc1.Recordset.Cancel
            Unload Me
        End If
    Else
        Unload Me
    End If
Exit_btnSair_Click:
    Exit Sub

Err_btnSair_Click:
    'Caso o Undo não esteja disponível, gerará um erro, assim
    Unload Me
    
    Resume Exit_btnSair_Click

End Sub

'Private Sub Calendar1_DblClick()
'    oObjeto.Text = Calendar1.Value
'    oObjeto.SetFocus
'    Calendar1_LostFocus
'End Sub

'Private Sub Calendar1_LostFocus()
'    'Tentei mudar o DataField do calendário, mas não resolveu, por isso essas linhas...
'    'Os eventos no VB são deploráveis, nem o visible = false no calendário funcionou...
'    oObjeto.Text = Calendar1.Value
'    Calendar1.Visible = False
'    oObjeto.SetFocus
'End Sub

Private Sub edODS_DblClick()
    Dim cCod As String
    If cOperacao = "Visualizar" Then
        If Not IsLoaded("frmOdsVisual") Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            frmOdsLista.Show vbModal, Me
            frmOdsVisual.Show vbModal, Me
        End If
        
        Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
        cCod = Adodc1.Recordset.Fields("ODS").Value
        
        frmOdsVisual.Adodc1.Recordset.Find "ODS = " & cCod, , , 1
        
        'Unload frmPessoalVisual
        'Unload frmPessoalLista
        Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
            btnSair_Click
    End Select
End Sub

Private Sub Form_Load()
'Habilito ou não os cpos
    ControlaCampos Me
    
    Adodc1.ConnectionString = cStringConnect
    
    If IsLoaded("frmPessoalLista") Then
        Adodc1.RecordSource = frmPessoalLista.Adodc1.RecordSource
    Else
        Adodc1.RecordSource = "Select * From Pessoal order by REGISTRO"
    End If
    
    Adodc1.Refresh
    
    lblOperacao.Caption = "Operação atual : " & cOperacao
    txtREGISTRO.Locked = (cOperacao <> "Incluir")
    
    If cOperacao = "Incluir" Then
        Adodc1.Recordset.AddNew
    Else
        Adodc1.Recordset.AbsolutePosition = frmPessoalLista.Adodc1.Recordset.AbsolutePosition
    End If
    
    Adodc1.Enabled = (cOperacao = "Visualizar")
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If cOperacao = "Visualizar" Then
        frmPessoalLista.Adodc1.Recordset.AbsolutePosition = Me.Adodc1.Recordset.AbsolutePosition
    End If
End Sub
