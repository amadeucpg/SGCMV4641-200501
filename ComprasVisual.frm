VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmComprasVisual 
   Caption         =   "Compras"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7620
   ScaleMode       =   0  'User
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.MonthView Calendar1 
      Height          =   2370
      Left            =   3960
      TabIndex        =   75
      Top             =   2880
      Visible         =   0   'False
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   50921473
      CurrentDate     =   40730
   End
   Begin VB.CommandButton btnHelp 
      Height          =   375
      Left            =   5685
      Picture         =   "ComprasVisual.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Ajuda"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   3855
      Picture         =   "ComprasVisual.frx":0172
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Cancela"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   3495
      Picture         =   "ComprasVisual.frx":0274
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Sai salvando"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   375
      Left            =   4245
      Picture         =   "ComprasVisual.frx":0376
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Primeiro registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   375
      Left            =   4575
      Picture         =   "ComprasVisual.frx":0478
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Volta um registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   375
      Left            =   4935
      Picture         =   "ComprasVisual.frx":05EA
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Avança registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   375
      Left            =   5295
      Picture         =   "ComprasVisual.frx":075C
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Último registro"
      Top             =   6795
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   6570
      TabIndex        =   16
      Text            =   "1"
      Top             =   6795
      Width           =   735
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   7290
      Picture         =   "ComprasVisual.frx":085E
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   6795
      Width           =   375
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6210
      Left            =   15
      TabIndex        =   39
      Top             =   525
      Width           =   11745
      _ExtentX        =   20717
      _ExtentY        =   10954
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Cadastro"
      TabPicture(0)   =   "ComprasVisual.frx":09D0
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "FrameCadastro"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Acompanhamento"
      TabPicture(1)   =   "ComprasVisual.frx":09EC
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "FrameAcompanhamento"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame FrameAcompanhamento 
         BorderStyle     =   0  'None
         Height          =   5715
         Left            =   30
         TabIndex        =   41
         Top             =   360
         Width           =   11520
         Begin VB.CommandButton btnJustificativaNF 
            Caption         =   "Emitir Justificativa de NF"
            Height          =   375
            Left            =   7680
            TabIndex        =   71
            Top             =   5280
            Width           =   2055
         End
         Begin VB.TextBox edIF 
            DataField       =   "IF"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7725
            Locked          =   -1  'True
            TabIndex        =   22
            Top             =   1500
            Width           =   1305
         End
         Begin VB.ComboBox cmbModalidade 
            DataField       =   "MODALIDADE"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "ComprasVisual.frx":0A08
            Left            =   7740
            List            =   "ComprasVisual.frx":0A15
            Sorted          =   -1  'True
            TabIndex        =   21
            Top             =   960
            Width           =   2280
         End
         Begin VB.CommandButton btnF3DataRequisicao 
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
            Left            =   9645
            Style           =   1  'Graphical
            TabIndex        =   65
            ToolTipText     =   "Chama tabela"
            Top             =   2430
            Width           =   375
         End
         Begin VB.TextBox txtSITUAÇÃO 
            DataField       =   "SITUAÇÃO"
            DataSource      =   "Adodc1"
            Height          =   825
            Left            =   90
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   64
            Text            =   "ComprasVisual.frx":0A4D
            Top             =   4335
            Width           =   11310
         End
         Begin VB.CommandButton btnF3Comprador 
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
            Left            =   3165
            Style           =   1  'Graphical
            TabIndex        =   20
            ToolTipText     =   "Chama tabela"
            Top             =   840
            Width           =   375
         End
         Begin VB.CommandButton btnF3IF 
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
            Left            =   9060
            Style           =   1  'Graphical
            TabIndex        =   24
            ToolTipText     =   "Chama tabela"
            Top             =   1500
            Width           =   375
         End
         Begin VB.CommandButton btnF3DataEntrega 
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
            Left            =   9090
            Style           =   1  'Graphical
            TabIndex        =   35
            ToolTipText     =   "Chama tabela"
            Top             =   3840
            Width           =   375
         End
         Begin VB.CommandButton btnF3DataPedido 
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
            Left            =   9105
            Style           =   1  'Graphical
            TabIndex        =   33
            ToolTipText     =   "Chama tabela"
            Top             =   3360
            Width           =   375
         End
         Begin VB.TextBox edPedido 
            DataField       =   "PEDIDO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7755
            TabIndex        =   30
            Top             =   2925
            Width           =   1845
         End
         Begin VB.TextBox edDataPedido 
            DataField       =   "PEDIDO DATA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7755
            TabIndex        =   32
            Top             =   3360
            Width           =   1320
         End
         Begin VB.TextBox edDataEntrega 
            DataField       =   "CONCLUSÃO"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "dd/MM/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7740
            TabIndex        =   34
            Top             =   3825
            Width           =   1335
         End
         Begin VB.TextBox edRequisicao 
            DataField       =   "REQUISIÇÃO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7740
            TabIndex        =   26
            Top             =   1950
            Width           =   1320
         End
         Begin VB.TextBox edDataRequisicao 
            DataField       =   "REQUISIÇÃO DATA"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "dd/MM/yy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   7755
            TabIndex        =   28
            Top             =   2445
            Width           =   1845
         End
         Begin VB.TextBox txtINÍCIODOPROCESSO 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            DataField       =   "INÍCIO DO PROCESSO"
            DataSource      =   "Adodc1"
            Enabled         =   0   'False
            Height          =   285
            Left            =   1950
            Locked          =   -1  'True
            TabIndex        =   18
            Top             =   360
            Width           =   1215
         End
         Begin VB.TextBox edCARGO 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            DataField       =   "CARGO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1950
            Locked          =   -1  'True
            TabIndex        =   23
            Top             =   1395
            Width           =   2655
         End
         Begin VB.TextBox txtREQUISIÇÃO 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            DataField       =   "REGISTRO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1935
            Locked          =   -1  'True
            TabIndex        =   25
            Top             =   1830
            Width           =   1260
         End
         Begin VB.TextBox txtFORNECEDOR 
            DataField       =   "FORNECEDOR"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1920
            TabIndex        =   27
            Top             =   2265
            Width           =   3375
         End
         Begin VB.TextBox txtNOTAFISCAL 
            DataField       =   "NOTA FISCAL"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1920
            TabIndex        =   29
            Top             =   2835
            Width           =   3375
         End
         Begin VB.TextBox txtPREÇO 
            DataField       =   "PREÇO"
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
            Left            =   1920
            TabIndex        =   31
            Top             =   3255
            Width           =   1875
         End
         Begin MSDataListLib.DataCombo cmbComprador 
            Bindings        =   "ComprasVisual.frx":0A54
            DataField       =   "COMPRADOR"
            DataSource      =   "Adodc1"
            Height          =   315
            Left            =   1920
            TabIndex        =   19
            ToolTipText     =   "Comprador"
            Top             =   840
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "SIGLA"
            BoundColumn     =   "SIGLA"
            Text            =   ""
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Pedido"
            Height          =   195
            Index           =   23
            Left            =   7155
            TabIndex        =   62
            Top             =   2955
            Width           =   495
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Data do Pedido"
            Height          =   195
            Index           =   19
            Left            =   6570
            TabIndex        =   61
            Top             =   3405
            Width           =   1110
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Data de entrega"
            Height          =   195
            Index           =   18
            Left            =   6555
            TabIndex        =   60
            Top             =   3900
            Width           =   1155
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Item Financeiro"
            Height          =   195
            Index           =   5
            Left            =   6555
            TabIndex        =   59
            Top             =   1500
            Width           =   1080
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Requisição"
            Height          =   195
            Index           =   4
            Left            =   6885
            TabIndex        =   58
            Top             =   1995
            Width           =   795
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Data da requisição"
            Height          =   195
            Index           =   3
            Left            =   6360
            TabIndex        =   57
            Top             =   2490
            Width           =   1335
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Modalidade"
            Height          =   195
            Index           =   2
            Left            =   6855
            TabIndex        =   56
            Top             =   1005
            Width           =   825
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Comprador"
            Height          =   195
            Index           =   12
            Left            =   1110
            TabIndex        =   49
            Top             =   825
            Width           =   765
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Início do Processo"
            Height          =   195
            Index           =   7
            Left            =   570
            TabIndex        =   48
            Top             =   405
            Width           =   1335
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Cargo"
            Height          =   195
            Index           =   20
            Left            =   1485
            TabIndex        =   47
            Top             =   1440
            Width           =   420
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Registro"
            Height          =   195
            Index           =   15
            Left            =   1275
            TabIndex        =   46
            Top             =   1845
            Width           =   585
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Fornecedor"
            Height          =   195
            Index           =   21
            Left            =   1080
            TabIndex        =   45
            Top             =   2325
            Width           =   810
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Nota Fiscal"
            Height          =   195
            Index           =   22
            Left            =   1020
            TabIndex        =   44
            Top             =   2820
            Width           =   795
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Preço"
            Height          =   195
            Index           =   14
            Left            =   1455
            TabIndex        =   43
            Top             =   3330
            Width           =   420
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "SITUAÇÃO"
            Height          =   195
            Index           =   10
            Left            =   135
            TabIndex        =   42
            Top             =   4065
            Width           =   810
         End
      End
      Begin VB.Frame FrameCadastro 
         BorderStyle     =   0  'None
         Height          =   5700
         Left            =   -74880
         TabIndex        =   40
         Top             =   360
         Width           =   11520
         Begin VB.ComboBox cmbSolicitante 
            DataField       =   "SOLICITANTE"
            DataSource      =   "Adodc1"
            Height          =   315
            ItemData        =   "ComprasVisual.frx":0A69
            Left            =   1560
            List            =   "ComprasVisual.frx":0A82
            TabIndex        =   76
            Tag             =   "1"
            Top             =   480
            Width           =   1095
         End
         Begin VB.TextBox Text1 
            DataField       =   "LIMITE PARA COMPRA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   1560
            TabIndex        =   73
            ToolTipText     =   "Início do processo"
            Top             =   1080
            Width           =   1290
         End
         Begin VB.CommandButton btnImprimirAcompanhamento 
            Caption         =   "Imprimir Acompanhamento de Compra"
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
            Left            =   6720
            TabIndex        =   72
            Top             =   1080
            Width           =   3855
         End
         Begin VB.TextBox edDescEquipamento 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            DataField       =   "EQUIPAMENTO"
            DataSource      =   "Adodc2"
            Height          =   285
            Left            =   6600
            Locked          =   -1  'True
            TabIndex        =   69
            Top             =   480
            Width           =   4065
         End
         Begin VB.TextBox edDesc_Item 
            DataField       =   "DESCRIÇÃO DO ITEM"
            DataSource      =   "Adodc1"
            Height          =   675
            Left            =   15
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   68
            Tag             =   "1"
            Text            =   "ComprasVisual.frx":0AB8
            ToolTipText     =   "Descrição do item"
            Top             =   2055
            Width           =   11310
         End
         Begin VB.TextBox edEstrutura 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            DataField       =   "USINA"
            DataSource      =   "Adodc2"
            Height          =   285
            Left            =   4485
            Locked          =   -1  'True
            TabIndex        =   5
            Top             =   480
            Width           =   1245
         End
         Begin VB.TextBox edUnidade 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            DataField       =   "UNIDADE"
            DataSource      =   "Adodc2"
            Height          =   285
            Left            =   5730
            Locked          =   -1  'True
            TabIndex        =   6
            Top             =   480
            Width           =   870
         End
         Begin VB.TextBox edObservacao 
            DataField       =   "OBSERVAÇÕES"
            DataSource      =   "Adodc1"
            Height          =   675
            Left            =   15
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   8
            Tag             =   "1"
            Text            =   "ComprasVisual.frx":0ABF
            ToolTipText     =   "Observação"
            Top             =   4140
            Width           =   11310
         End
         Begin VB.TextBox edJustificativa 
            DataField       =   "JUSTIFICATIVA"
            DataSource      =   "Adodc1"
            Height          =   675
            Left            =   0
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   7
            Tag             =   "1"
            Text            =   "ComprasVisual.frx":0AC6
            ToolTipText     =   "Justificativa"
            Top             =   3075
            Width           =   11310
         End
         Begin VB.CommandButton btnF3ODS 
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
            Height          =   285
            Left            =   3975
            Style           =   1  'Graphical
            TabIndex        =   4
            ToolTipText     =   "Chama tabela"
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox edODS 
            DataField       =   "ODS"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   3090
            TabIndex        =   3
            Tag             =   "1"
            ToolTipText     =   "ODS"
            Top             =   480
            Width           =   900
         End
         Begin VB.CommandButton btnF3Solicitante 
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
            Height          =   285
            Left            =   2625
            Style           =   1  'Graphical
            TabIndex        =   2
            ToolTipText     =   "Chama tabela"
            Top             =   480
            Width           =   375
         End
         Begin VB.TextBox edInicio 
            DataField       =   "INÍCIO DO PROCESSO"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   15
            TabIndex        =   0
            ToolTipText     =   "Início do processo"
            Top             =   480
            Width           =   1290
         End
         Begin MSDataListLib.DataCombo cmbSolicitantex 
            Bindings        =   "ComprasVisual.frx":0ACD
            DataField       =   "SOLICITANTE"
            DataSource      =   "Adodc1"
            Height          =   315
            Left            =   240
            TabIndex        =   1
            Tag             =   "1"
            ToolTipText     =   "Solicitante"
            Top             =   5160
            Visible         =   0   'False
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            ListField       =   "SIGLA"
            BoundColumn     =   "SIGLA"
            Text            =   ""
         End
         Begin VB.Label lblFieldLabel 
            AutoSize        =   -1  'True
            Caption         =   "Prazo para compra"
            Height          =   195
            Index           =   0
            Left            =   60
            TabIndex        =   74
            Top             =   1080
            Width           =   1335
         End
         Begin VB.Label LabelODS 
            Caption         =   "Equipamento"
            Height          =   255
            Index           =   11
            Left            =   6600
            TabIndex        =   70
            Top             =   180
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Estrutura"
            Height          =   255
            Index           =   8
            Left            =   4485
            TabIndex        =   67
            Top             =   180
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Unidade"
            Height          =   255
            Index           =   9
            Left            =   5730
            TabIndex        =   66
            Top             =   180
            Width           =   975
         End
         Begin VB.Label Label4 
            Caption         =   "Observação"
            Height          =   255
            Left            =   15
            TabIndex        =   55
            Top             =   3900
            Width           =   2775
         End
         Begin VB.Label Label3 
            Caption         =   "Justificativa (por quê e consequências da não aquisição)"
            Height          =   255
            Left            =   15
            TabIndex        =   54
            Top             =   2835
            Width           =   4410
         End
         Begin VB.Label Label2 
            Caption         =   "Descrição do item"
            Height          =   255
            Left            =   15
            TabIndex        =   53
            Top             =   1815
            Width           =   6285
         End
         Begin VB.Label lblFieldLabel 
            AutoSize        =   -1  'True
            Caption         =   "Nº da ODS"
            Height          =   195
            Index           =   9
            Left            =   3105
            TabIndex        =   52
            Top             =   180
            Width           =   795
         End
         Begin VB.Label lblFieldLabel 
            AutoSize        =   -1  'True
            Caption         =   "Solicitante"
            Height          =   195
            Index           =   8
            Left            =   1530
            TabIndex        =   51
            Top             =   180
            Width           =   735
         End
         Begin VB.Label lblFieldLabel 
            AutoSize        =   -1  'True
            Caption         =   "Início do Proceso"
            Height          =   195
            Index           =   6
            Left            =   75
            TabIndex        =   50
            Top             =   180
            Width           =   1260
         End
      End
   End
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "PROCESSO"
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
      TabIndex        =   36
      Text            =   "Processo"
      Top             =   0
      Width           =   1695
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   15
      Top             =   6840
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
   Begin MSAdodcLib.Adodc AdodcItens 
      Height          =   330
      Left            =   1935
      Top             =   6840
      Visible         =   0   'False
      Width           =   2220
      _ExtentX        =   3916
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
      Caption         =   "AdodcItens"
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
      Height          =   330
      Left            =   9150
      Top             =   6825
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
   Begin MSAdodcLib.Adodc AdodcF3 
      Height          =   330
      Left            =   6240
      Top             =   240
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
   Begin MSAdodcLib.Adodc Adodc10 
      Height          =   330
      Left            =   8160
      Top             =   0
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
      Caption         =   "Adodc10"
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
   Begin MSAdodcLib.Adodc Adodc3 
      Height          =   330
      Left            =   9480
      Top             =   240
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
      Caption         =   "Adodc3"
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
      TabIndex        =   63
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
      TabIndex        =   38
      Top             =   0
      Width           =   8415
   End
   Begin VB.Label Label25 
      Caption         =   "CEM - Processo nº: "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   0
      TabIndex        =   37
      Top             =   0
      Width           =   2460
   End
End
Attribute VB_Name = "frmComprasVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo Err_Sub
    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        edProcura.Text = Adodc1.Recordset.Fields("PROCESSO").Value
        'Dados da ODS
        Adodc2.RecordSource = "SELECT USINA,UNIDADE,COD_EQUIP,EQUIPAMENTO FROM ODS WHERE ODS=" & Adodc1.Recordset.Fields("ODS").Value
        Adodc2.Refresh
    Else
        edProcura.Text = 0
    End If
        
    'Itens da Compra
'    AdodcItens.RecordSource = "SELECT * FROM COMPRASITENS WHERE PROCESSO=" & edProcura.Text
'    AdodcItens.Refresh
    
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnExcluirItem_Click()
On Error GoTo Err_Sub
    If AdodcItens.Recordset.RecordCount > 0 Then
        If MsgBox("Você deseja realmente excluir um registro", vbOKCancel, "Atenção!") = vbOK Then
            AdodcItens.Recordset.Delete 1
        End If
    End If
    
Exit_Err_Sub:
    Exit Sub

Err_Sub:
    MsgBox "Erro " & Err.Description
    
    Resume Exit_Err_Sub
End Sub

Private Sub btnF3Apropriar_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - Máquinas"
    frmF3.chkAjustar.Value = 1
    
    frmF3.Adodc1.RecordSource = "SELECT Produtos.CodigoDoProduto, Produtos.NomeDoProduto FROM Produtos WHERE (((Produtos.[TOTAL AMORTIZAR])>0)) ORDER BY Produtos.CodigoDoProduto"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("APROPRIAR").Value = cRetorno1
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3CodAlmox_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - Almoxarifado"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("LOTEALMOX").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("LOTEALMOX").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT Lote, DescriAbreviada AS [Descrição Abreviada], DescriDetalhada AS [Descrição Detalada] FROM Almoxarifado ORDER BY Almoxarifado.Lote"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("LOTEALMOX").Value = cRetorno1
        Adodc1.Recordset.Fields("DESCALMOX").Value = cRetorno3
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3Comprador_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    frmF3.Text3.Text = "3"
    frmF3.Adodc1.RecordSource = "SELECT SIGLA, NOME, CARGO, REGISTRO FROM PESSOAL WHERE [SAÍDA] IS NULL   ORDER BY SIGLA"
    frmF3.Adodc1.Refresh
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("COMPRADOR").Value = cRetorno1
        
        'Essa análise é devido as áreas que não possuem registro
        If cRetorno3 <> "" Then
            Adodc1.Recordset.Fields("CARGO").Value = cRetorno3
        End If
        If cRetorno4 <> "" Then
            Adodc1.Recordset.Fields("REGISTRO").Value = cRetorno4
        End If
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3DataEntrega_Click()
On Error GoTo Err_Sub
    edDataEntrega_Click
    
    If lOk Then
        If edDataEntrega.Text <> "" Then
            Calendar1.Value = edDataEntrega.Text
        Else
            Calendar1.Value = Date
        End If
        
        Set oObjeto = edDataEntrega
        
        Calendar1.Visible = True
        Calendar1.SetFocus
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub
Private Sub btnF3DataPedido_Click()
On Error GoTo Err_Sub
    If edDataPedido.Text <> "" Then
        Calendar1.Value = edDataPedido.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = edDataPedido
    
    Calendar1.Visible = True
    Calendar1.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3DataRequisicao_Click()
On Error GoTo Err_Sub
    If edDataRequisicao.Text <> "" Then
        Calendar1.Value = edDataRequisicao.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = edDataRequisicao
    
    Calendar1.Visible = True
    Calendar1.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3IF_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - IF"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT * FROM [IF] ORDER BY [IF]"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("IF").Value = cRetorno1
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3ODS_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - ODS"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("ODS").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("ODS").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT DISTINCT ODS,USINA,UNIDADE,COD_EQUIP,EQUIPAMENTO FROM ODS ORDER BY ODS"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("ODS").Value = cRetorno1
        
        Adodc2.RecordSource = "SELECT USINA,UNIDADE,COD_EQUIP,EQUIPAMENTO FROM ODS WHERE ODS=" & cRetorno1
        Adodc2.Refresh
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3Solicitante_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("SOLICITANTE").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("SOLICITANTE").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT SIGLA, NOME, CARGO FROM PESSOAL  WHERE [SAÍDA] IS NULL ORDER BY SIGLA"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("SOLICITANTE").Value = cRetorno1
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnJustificativaNF_Click()
On Error GoTo Errado
Dim strProcesso As Integer

    strProcesso = Adodc1.Recordset!PROCESSO
    
    If cOperacao = "Alterar" Then
        lOk = True
    
        If cmbModalidade.Text = "PEDIDO DE COMPRA" Then
            If cmbComprador.Text = "" Or cmbModalidade.Text = "" Or edIF.Text = "" Or _
                edRequisicao.Text = "" Or txtFornecedor.Text = "" Or edDataRequisicao.Text = "" Or _
                txtNOTAFISCAL.Text = "" Or edPedido.Text = "" Or edDataPedido.Text = "" Or _
                txtPREÇO.Text = "" Then
                MsgBox "Desculpe-me, mas você deve preencher todos os campos obrigatórios, eles ficarão em destaque"
                
                cmbComprador.BackColor = 8454143
                cmbModalidade.BackColor = cmbComprador.BackColor
                edIF.BackColor = cmbComprador.BackColor
                edRequisicao.BackColor = cmbComprador.BackColor
                txtFornecedor.BackColor = cmbComprador.BackColor
                edDataRequisicao.BackColor = cmbComprador.BackColor
                txtNOTAFISCAL.BackColor = cmbComprador.BackColor
                edPedido.BackColor = cmbComprador.BackColor
                edDataPedido.BackColor = cmbComprador.BackColor
                txtPREÇO.BackColor = cmbComprador.BackColor
                
                
                lOk = False
                cmbComprador.SetFocus
            End If
        Else
            If cmbComprador.Text = "" Or cmbModalidade.Text = "" Or edIF.Text = "" Or _
                txtFornecedor.Text = "" Or _
                txtNOTAFISCAL.Text = "" Or txtPREÇO.Text = "" Then
                MsgBox "Desculpe-me, mas você deve preencher todos os campos obrigatórios, eles ficarão em destaque"
                            
                cmbComprador.BackColor = 8454143
                cmbModalidade.BackColor = cmbComprador.BackColor
                edIF.BackColor = cmbComprador.BackColor
                txtFornecedor.BackColor = cmbComprador.BackColor
                txtNOTAFISCAL.BackColor = cmbComprador.BackColor
                txtPREÇO.BackColor = cmbComprador.BackColor
                
                
                lOk = False
                cmbComprador.SetFocus
            End If
        End If
        
        If Not lOk Then Exit Sub

        If MsgBox("Deseja salvar as alterações e imprimir a justificativa de compras?", vbYesNo) = vbYes Then
            btnOk_Click
        Else
            Exit Sub
        End If
    End If
    
    
    rsRelat.Open "select * from compras where processo=" & strProcesso, cnn, adOpenStatic, adLockReadOnly
    Set rptJustificativaNF.DataSource = rsRelat
        
    rptJustificativaNF.Show vbModal
    
    rsRelat.Close
    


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
        MsgBox "Desculpe-me, mas você não digitou o número do processo p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        Adodc1.Recordset.Find "PROCESSO ='" & cPesq & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o processo " & edProcura.Text
            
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
Dim nItem As Integer
On Error GoTo Err_Sub
    Dim vCampo As Variant
    If (cOperacao = "Incluir") Or (cOperacao = "Alterar") Then
        If Not Requerido(Me) Then
            Exit Sub
        End If
        
        Adodc1.Recordset.Update
        
        'Acerto os Itens da Compra
        If AdodcItens.Recordset.RecordCount > 0 Then
            nItem = 0
            AdodcItens.Recordset.MoveFirst
            While Not AdodcItens.Recordset.EOF
                nItem = nItem + 1
                AdodcItens.Recordset.Fields("PROCESSO").Value = Adodc1.Recordset.Fields("PROCESSO").Value
                AdodcItens.Recordset.Fields("ITEM").Value = nItem
                AdodcItens.Recordset.MoveNext
            Wend
            AdodcItens.Recordset.MoveFirst
            AdodcItens.Recordset.Update
        End If
        
        Unload Me
        
        If cOperacao = "Incluir" Then
            Unload frmComprasLista
            frmComprasLista.Show
            frmComprasLista.Adodc1.Recordset.MoveLast
        Else: cOperacao = "Alterar"
            vCampo = frmComprasLista.Adodc1.Recordset.Fields(0).Value
            frmComprasLista.Adodc1.Recordset.Requery
            'Necessário o Find devido o apontador se perder devido ao Requery
            'e assim funciona também qdo a tb está filtrada
            frmComprasLista.Adodc1.Recordset.Find "PROCESSO= " & vCampo, , , 1
        End If
    Else
        Unload Me
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnPrimeiroReg_Click()
On Error GoTo Err_Sub
    Adodc1.Recordset.MoveFirst
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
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
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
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
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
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
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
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

Private Sub Calendar1_DblClick()
On Error GoTo Err_Sub
    oObjeto.Text = Calendar1.Value
    oObjeto.SetFocus
    Calendar1_LostFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub Calendar1_LostFocus()
On Error GoTo Err_Sub
    'Tentei mudar o DataField do calendário, mas não resolveu, por isso essas linhas...
    'Os eventos no VB são deploráveis, nem o visible = false no calendário funcionou...
    oObjeto.Text = Calendar1.Value
    Calendar1.Visible = False
    oObjeto.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub cmbComprador_LostFocus()
On Error GoTo Errado
'    Dim i As Integer
'    lOk = False
'
'    Adodc10.Recordset.MoveFirst
'
'    Do While Not Adodc10.Recordset.EOF
'        If Adodc10.Recordset.Fields("SIGLA") = cmbComprador.Text Then
'            lOk = True
'            Exit Do
'        End If
'        Adodc10.Recordset.MoveNext
'    Loop
'
'    If Not lOk Then
'        cmbComprador.Text = ""
'    Else
'        'Tem que ser o objeto pq o valor do Adodc1 ainda não está atualizado
'        'quando uso o dbCombo...outro pau do VB
'        AdodcF3.RecordSource = "SELECT CARGO,REGISTRO FROM PESSOAL WHERE SIGLA = '" & cmbComprador.Text & "'"
'        AdodcF3.Refresh
'
'        Adodc1.Recordset.Fields("CARGO") = AdodcF3.Recordset.Fields("CARGO")
'        Adodc1.Recordset.Fields("REGISTRO") = AdodcF3.Recordset.Fields("REGISTRO")
'    End If
'
'
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub cmbModalidade_LostFocus()
On Error GoTo Errado
    Dim i As Integer
    lOk = False
    
    For i = 0 To cmbModalidade.ListCount - 1
        If cmbModalidade.List(i) = cmbModalidade.Text Then
            lOk = True
            Exit For
        End If
    Next i
    
    If Not lOk Then
        cmbModalidade.Text = ""
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub cmbSolicitante_LostFocus()
On Error GoTo Errado
'    Dim i As Integer
'    lOk = False
'
'    Adodc10.Recordset.MoveFirst
'
'    Do While Not Adodc10.Recordset.EOF
'        If Adodc10.Recordset.Fields("SIGLA") = cmbSolicitante.Text Then
'            lOk = True
'            Exit Do
'        End If
'        Adodc10.Recordset.MoveNext
'    Loop
'
'    If Not lOk Then
'        cmbSolicitante.Text = ""
'    End If
'
'
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub DataGrid1_AfterColEdit(ByVal ColIndex As Integer)
On Error GoTo Errado
    AdodcItens.Recordset.Fields("TOTAL").Value = AdodcItens.Recordset.Fields("QUANT").Value * AdodcItens.Recordset.Fields("valorunit").Value


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub DataGrid1_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Errado
    If AdodcItens.Recordset.RecordCount = 0 Then
        AdodcItens.Recordset.AddNew
    End If
    
    'AdodcItens.Recordset.Fields("TOTAL").Value = AdodcItens.Recordset.Fields("QUANT").Value * AdodcItens.Recordset.Fields("valorunit").Value


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub edDataEntrega_Click()
On Error GoTo Err_Sub
    lOk = True

    If cmbModalidade.Text = "PEDIDO DE COMPRA" Then
        If cmbComprador.Text = "" Or cmbModalidade.Text = "" Or edIF.Text = "" Or _
            edRequisicao.Text = "" Or txtFornecedor.Text = "" Or edDataRequisicao.Text = "" Or _
            txtNOTAFISCAL.Text = "" Or edPedido.Text = "" Or edDataPedido.Text = "" Or _
            txtPREÇO.Text = "" Then
            MsgBox "Desculpe-me, mas você deve preencher todos os campos obrigatórios, eles ficarão em destaque"
            
            cmbComprador.BackColor = 8454143
            cmbModalidade.BackColor = cmbComprador.BackColor
            edIF.BackColor = cmbComprador.BackColor
            edRequisicao.BackColor = cmbComprador.BackColor
            txtFornecedor.BackColor = cmbComprador.BackColor
            edDataRequisicao.BackColor = cmbComprador.BackColor
            txtNOTAFISCAL.BackColor = cmbComprador.BackColor
            edPedido.BackColor = cmbComprador.BackColor
            edDataPedido.BackColor = cmbComprador.BackColor
            txtPREÇO.BackColor = cmbComprador.BackColor
            
            
            lOk = False
            cmbComprador.SetFocus
        End If
    Else
        If cmbComprador.Text = "" Or cmbModalidade.Text = "" Or edIF.Text = "" Or _
            txtFornecedor.Text = "" Or _
            txtNOTAFISCAL.Text = "" Or txtPREÇO.Text = "" Then
            MsgBox "Desculpe-me, mas você deve preencher todos os campos obrigatórios, eles ficarão em destaque"
                        
            cmbComprador.BackColor = 8454143
            cmbModalidade.BackColor = cmbComprador.BackColor
            edIF.BackColor = cmbComprador.BackColor
            txtFornecedor.BackColor = cmbComprador.BackColor
            txtNOTAFISCAL.BackColor = cmbComprador.BackColor
            txtPREÇO.BackColor = cmbComprador.BackColor
            
            
            lOk = False
            cmbComprador.SetFocus
        End If
    End If
    
    If Not lOk Then
        edDataEntrega.Text = ""
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub edDataEntrega_GotFocus()
    edDataEntrega_Click
End Sub

Private Sub edODS_DblClick()
On Error GoTo Err_Sub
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
        
        'Unload frmComprasVisual
        'Unload frmComprasLista
        Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub edODS_LostFocus()
On Error GoTo Errado
    AdodcF3.RecordSource = "select ods from ods where ods=" & edODS.Text
    AdodcF3.Refresh
    
    If AdodcF3.Recordset.EOF Then
        edODS.Text = ""
    Else
        Adodc2.RecordSource = "SELECT USINA,UNIDADE,COD_EQUIP,EQUIPAMENTO FROM ODS WHERE ODS=" & edODS.Text
        Adodc2.Refresh
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo Errado
    Select Case KeyAscii
        Case vbKeyEscape
            btnSair_Click
    End Select


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub Form_Load()
On Error GoTo Err_Sub
    SSTab1.Tab = 0
    'Habilito ou não os cpos
    ControlaCampos Me
    
    btnImprimirAcompanhamento.Enabled = True
    
    btnJustificativaNF.Enabled = True
    
    AdodcF3.ConnectionString = cStringConnect
    
    Adodc10.ConnectionString = cStringConnect
    Adodc10.RecordSource = "SELECT SIGLA FROM AREASCEM ORDER BY SIGLA"
    Adodc10.Refresh
    
    Adodc3.ConnectionString = cStringConnect
    Adodc3.RecordSource = "SELECT SIGLA FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY SIGLA"
    Adodc3.Refresh
    
    Adodc2.ConnectionString = cStringConnect
    AdodcItens.ConnectionString = cStringConnect
    Adodc1.ConnectionString = cStringConnect
        
    If IsLoaded("frmComprasLista") Then
        Adodc1.RecordSource = frmComprasLista.Adodc1.RecordSource
    Else
        Adodc1.RecordSource = "SELECT * FROM COMPRAS ORDER BY PROCESSO"
    End If
    
    Adodc1.Refresh
    
    lblOperacao.Caption = "Operação atual : " & cOperacao
    Calendar1.Top = 1665
    Calendar1.Left = 6165
    
    If cOperacao = "Incluir" Then
    
        btnJustificativaNF.Visible = False
        Adodc1.Recordset.AddNew
        
        
        Adodc1.Recordset.Fields("INÍCIO DO PROCESSO") = Date
        Adodc1.Recordset.Fields("SOLICITANTE") = cUsuario
    End If
    
    Adodc1.Enabled = (cOperacao = "Visualizar")
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Err_Sub
'    If cOperacao = "Visualizar" And IsLoaded(frmComprasLista.Name) Then
'        frmComprasLista.Adodc1.Recordset.AbsolutePosition = Me.Adodc1.Recordset.AbsolutePosition
'    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub
Private Sub btnImprimirAcompanhamento_Click()
On Error GoTo Errado

    rsRelat.Open "Select * From compras where processo=" & Adodc1.Recordset.Fields("PROCESSO"), cnn, adOpenStatic, adLockReadOnly
    Set rptAcompanhamentoCompras.DataSource = rsRelat
    rptAcompanhamentoCompras.Show vbModal, Me
    rsRelat.Close


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

