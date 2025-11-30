VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmOdsListaCanceladas 
   Caption         =   "ODS"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13245
   FillColor       =   &H8000000F&
   Icon            =   "ODSListaCanceladas.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   14120.6
   ScaleMode       =   0  'User
   ScaleWidth      =   13378.8
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkAguardandoRelatorio 
      Caption         =   "Falta Relatório"
      Height          =   195
      Left            =   2520
      TabIndex        =   88
      Top             =   8280
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton btnPDF 
      Height          =   495
      Left            =   12360
      MaskColor       =   &H8000000F&
      Picture         =   "ODSListaCanceladas.frx":1CCA
      Style           =   1  'Graphical
      TabIndex        =   87
      ToolTipText     =   "Visualizar impressão"
      Top             =   7875
      UseMaskColor    =   -1  'True
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton btnImprimir 
      Height          =   495
      Left            =   8280
      MaskColor       =   &H8000000F&
      Picture         =   "ODSListaCanceladas.frx":2594
      Style           =   1  'Graphical
      TabIndex        =   86
      ToolTipText     =   "Visualizar impressão"
      Top             =   7875
      UseMaskColor    =   -1  'True
      Width           =   495
   End
   Begin VB.CommandButton btnExportarExcel 
      Height          =   495
      Left            =   7770
      Picture         =   "ODSListaCanceladas.frx":2BFE
      Style           =   1  'Graphical
      TabIndex        =   85
      ToolTipText     =   "Exportar para Excel"
      Top             =   7875
      Width           =   495
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "ODSListaCanceladas.frx":3040
      Height          =   3795
      Left            =   120
      TabIndex        =   24
      Top             =   120
      Width           =   12975
      _ExtentX        =   22886
      _ExtentY        =   6694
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
         DataField       =   "ODS_Principal"
         Caption         =   "Principal"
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
            ColumnWidth     =   802,864
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   651,683
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   802,864
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   893,916
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   999,858
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1454,547
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   999,858
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   605,87
         EndProperty
         BeginProperty Column08 
            ColumnWidth     =   772,513
         EndProperty
         BeginProperty Column09 
            ColumnWidth     =   2000,288
         EndProperty
         BeginProperty Column10 
            ColumnWidth     =   7000,15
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
      TabIndex        =   73
      Text            =   "Text1"
      Top             =   5640
      Width           =   615
   End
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
      Left            =   60
      TabIndex        =   61
      Top             =   3915
      Width           =   13095
      Begin VB.TextBox Desc_Servico 
         DataField       =   "DESC1"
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
         Height          =   495
         Left            =   1080
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   82
         Tag             =   "1"
         Top             =   240
         Width           =   5895
      End
      Begin VB.TextBox Situacao 
         DataField       =   "RELATÓRIO"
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
         Height          =   495
         Left            =   1080
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   81
         Top             =   885
         Width           =   5895
      End
      Begin VB.TextBox txtHHUtilizadas 
         DataField       =   "HHREAL"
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
         Height          =   300
         Left            =   11640
         Locked          =   -1  'True
         TabIndex        =   78
         ToolTipText     =   "Pedido"
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox txtPrevisaoHH 
         DataField       =   "HHPREVISAO"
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
         Height          =   300
         Left            =   10200
         Locked          =   -1  'True
         TabIndex        =   77
         ToolTipText     =   "Pedido"
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox txtPrioridade 
         DataField       =   "PRIORIDADE"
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
         Height          =   300
         Left            =   9600
         Locked          =   -1  'True
         TabIndex        =   72
         Top             =   480
         Width           =   1575
      End
      Begin VB.TextBox txtClassificacao 
         DataField       =   "MANUTENÇÃO"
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
         Height          =   300
         Left            =   11280
         Locked          =   -1  'True
         TabIndex        =   71
         Top             =   480
         Width           =   1695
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
         Left            =   7095
         Locked          =   -1  'True
         TabIndex        =   66
         Tag             =   "1"
         ToolTipText     =   "Previsão de término"
         Top             =   480
         Width           =   1095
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
         TabIndex        =   65
         ToolTipText     =   "Conclusão"
         Top             =   480
         Width           =   1095
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Indisponivel para execução."
         DataField       =   "indisponivel"
         DataSource      =   "Adodc1"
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
         Height          =   315
         Left            =   8520
         TabIndex        =   64
         Top             =   960
         Width           =   1695
      End
      Begin VB.CheckBox chkAguardando 
         Caption         =   "Aguardando Relatório"
         DataField       =   "AguardeRelatorio"
         DataSource      =   "Adodc1"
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
         Height          =   315
         Left            =   7080
         TabIndex        =   63
         Top             =   960
         Width           =   1455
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
         Height          =   255
         Index           =   12
         Left            =   11640
         TabIndex        =   80
         Top             =   840
         Width           =   1335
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
         Height          =   255
         Index           =   4
         Left            =   10200
         TabIndex        =   79
         Top             =   840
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
         Index           =   19
         Left            =   150
         TabIndex        =   76
         Top             =   1005
         Width           =   855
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
         Left            =   7095
         TabIndex        =   70
         Top             =   240
         Width           =   1215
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
         Left            =   8400
         TabIndex        =   69
         Top             =   240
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
         Left            =   11280
         TabIndex        =   68
         Top             =   240
         Width           =   1335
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
         Left            =   9600
         TabIndex        =   67
         Top             =   240
         Width           =   975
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
         TabIndex        =   62
         Top             =   390
         Width           =   885
      End
   End
   Begin VB.Timer Timer3 
      Left            =   10800
      Top             =   5400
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
      TabIndex        =   25
      Top             =   5370
      Width           =   10215
      Begin VB.OptionButton optOrdem 
         Caption         =   "Por turma"
         Height          =   255
         Index           =   7
         Left            =   9000
         TabIndex        =   83
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Data conclusão"
         Height          =   255
         Index           =   6
         Left            =   5400
         TabIndex        =   52
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Previsão de conclusão"
         Height          =   255
         Index           =   4
         Left            =   6960
         TabIndex        =   31
         Top             =   240
         Width           =   1935
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Data abertura"
         Height          =   255
         Index           =   3
         Left            =   3960
         TabIndex        =   30
         Top             =   240
         Width           =   1455
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Titular"
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   29
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "ODS"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   28
         Top             =   240
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Cliente"
         Height          =   255
         Index           =   2
         Left            =   1920
         TabIndex        =   27
         Top             =   240
         Width           =   855
      End
      Begin VB.OptionButton optOrdem 
         Caption         =   "Estrutura"
         Height          =   255
         Index           =   5
         Left            =   3000
         TabIndex        =   26
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Timer Timer2 
      Left            =   11280
      Top             =   5400
   End
   Begin VB.Timer Timer1 
      Left            =   10320
      Top             =   5400
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   495
      Left            =   3810
      Picture         =   "ODSListaCanceladas.frx":3055
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Pesquisa código"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   495
      Left            =   4305
      Picture         =   "ODSListaCanceladas.frx":31C7
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Filtra"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   495
      Left            =   4800
      Picture         =   "ODSListaCanceladas.frx":3339
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Visualizar"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnAlterar 
      Height          =   375
      Left            =   12840
      Picture         =   "ODSListaCanceladas.frx":34AB
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Altera registro"
      Top             =   7995
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   8775
      Picture         =   "ODSListaCanceladas.frx":35AD
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Sai"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnNovoReg 
      Height          =   495
      Left            =   7275
      Picture         =   "ODSListaCanceladas.frx":36AF
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Novo registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   495
      Left            =   5295
      Picture         =   "ODSListaCanceladas.frx":37B1
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Primeiro registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   495
      Left            =   5790
      Picture         =   "ODSListaCanceladas.frx":38B3
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Volta um registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   495
      Left            =   6285
      Picture         =   "ODSListaCanceladas.frx":3A25
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Avança um registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   495
      Left            =   6780
      Picture         =   "ODSListaCanceladas.frx":3B97
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Último registro"
      Top             =   7875
      Width           =   495
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   3075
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
      TabIndex        =   13
      Top             =   5985
      Width           =   13095
      Begin VB.Frame Frame14 
         Caption         =   "Impactante"
         Height          =   615
         Left            =   8280
         TabIndex        =   89
         Top             =   840
         Width           =   1335
         Begin VB.ComboBox cboImpactante 
            Height          =   315
            ItemData        =   "ODSListaCanceladas.frx":3C99
            Left            =   120
            List            =   "ODSListaCanceladas.frx":3CA9
            TabIndex        =   90
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.CheckBox chkSemPrevisao 
         Caption         =   "Sem Previsão"
         Height          =   195
         Left            =   9960
         TabIndex        =   84
         Top             =   960
         Width           =   1335
      End
      Begin VB.Frame Frame12 
         Caption         =   "Turma"
         Height          =   615
         Left            =   10890
         TabIndex        =   59
         Top             =   240
         Width           =   2145
         Begin VB.ComboBox cboTurma 
            Height          =   315
            ItemData        =   "ODSListaCanceladas.frx":3CC9
            Left            =   120
            List            =   "ODSListaCanceladas.frx":3CCB
            Sorted          =   -1  'True
            TabIndex        =   60
            Text            =   "Todos"
            Top             =   240
            Width           =   1935
         End
      End
      Begin VB.CheckBox chkIndisponivel 
         Caption         =   "Indisponivel"
         Height          =   195
         Left            =   9960
         TabIndex        =   58
         Top             =   1500
         Width           =   1215
      End
      Begin VB.CommandButton btnFiltroAvancado 
         Caption         =   "Filtro avançado"
         Height          =   255
         Left            =   11520
         TabIndex        =   57
         Top             =   1470
         Width           =   1455
      End
      Begin VB.CommandButton btnLimparFiltros 
         Caption         =   "Limpar filtros"
         Height          =   255
         Left            =   11520
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   56
         Top             =   1155
         UseMaskColor    =   -1  'True
         Width           =   1455
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Caption         =   "Aplicar filtros"
         Height          =   255
         Left            =   11520
         MaskColor       =   &H8000000F&
         Style           =   1  'Graphical
         TabIndex        =   55
         Top             =   840
         UseMaskColor    =   -1  'True
         Width           =   1455
      End
      Begin VB.CheckBox chkSemLM 
         Caption         =   "Sem ODS's p/TS"
         Height          =   195
         Left            =   8280
         TabIndex        =   53
         Top             =   1500
         Width           =   1575
      End
      Begin VB.Frame Frame11 
         Caption         =   "Data de conclusão"
         Height          =   855
         Left            =   5880
         TabIndex        =   47
         Top             =   840
         Width           =   2265
         Begin VB.OptionButton optTodasConclusao 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   49
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optProPeriodoConclusao 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   990
            TabIndex        =   48
            Top             =   170
            Width           =   1215
         End
         Begin MSComCtl2.DTPicker dtpFimConclusao 
            Height          =   255
            Left            =   1140
            TabIndex        =   50
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   53870595
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioConclusao 
            Height          =   255
            Left            =   45
            TabIndex        =   51
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   53870595
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Unidade"
         Height          =   615
         Left            =   8460
         TabIndex        =   45
         Top             =   240
         Width           =   1095
         Begin VB.ComboBox cboUnidade 
            Height          =   315
            ItemData        =   "ODSListaCanceladas.frx":3CCD
            Left            =   120
            List            =   "ODSListaCanceladas.frx":3CCF
            Sorted          =   -1  'True
            TabIndex        =   46
            Text            =   "Todos"
            Top             =   240
            Width           =   855
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Estrutura"
         Height          =   615
         Left            =   7125
         TabIndex        =   43
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboEstrutura 
            Height          =   315
            ItemData        =   "ODSListaCanceladas.frx":3CD1
            Left            =   120
            List            =   "ODSListaCanceladas.frx":3CD3
            Sorted          =   -1  'True
            TabIndex        =   44
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Data de abertura"
         Height          =   855
         Left            =   3555
         TabIndex        =   38
         Top             =   840
         Width           =   2265
         Begin VB.OptionButton optPorPeriodoAbertura 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   960
            TabIndex        =   42
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optTodasAbertura 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   39
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFimAbertura 
            Height          =   255
            Left            =   1140
            TabIndex        =   40
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   53870595
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicioAbertura 
            Height          =   255
            Left            =   45
            TabIndex        =   41
            Top             =   525
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   450
            _Version        =   393216
            CustomFormat    =   "dd/MM/yy"
            Format          =   53870595
            CurrentDate     =   39736
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Classificação"
         Height          =   615
         Left            =   3855
         TabIndex        =   36
         Top             =   240
         Width           =   1935
         Begin VB.ComboBox cboClassificacao 
            Height          =   315
            ItemData        =   "ODSListaCanceladas.frx":3CD5
            Left            =   120
            List            =   "ODSListaCanceladas.frx":3CD7
            Sorted          =   -1  'True
            TabIndex        =   37
            Text            =   "Todos"
            Top             =   240
            Width           =   1695
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Titular"
         Height          =   615
         Left            =   9555
         TabIndex        =   34
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboResponsavel 
            Height          =   315
            ItemData        =   "ODSListaCanceladas.frx":3CD9
            Left            =   120
            List            =   "ODSListaCanceladas.frx":3CF8
            Sorted          =   -1  'True
            TabIndex        =   35
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Cliente"
         Height          =   615
         Left            =   5790
         TabIndex        =   32
         Top             =   240
         Width           =   1335
         Begin VB.ComboBox cboCliente 
            Height          =   315
            ItemData        =   "ODSListaCanceladas.frx":3D2C
            Left            =   120
            List            =   "ODSListaCanceladas.frx":3D2E
            Sorted          =   -1  'True
            TabIndex        =   33
            Text            =   "Todos"
            Top             =   240
            Width           =   1095
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Previsão de término"
         Height          =   855
         Left            =   120
         TabIndex        =   18
         Top             =   840
         Width           =   3345
         Begin VB.OptionButton optTodosPrevTerm 
            Caption         =   "Todas"
            Height          =   255
            Left            =   120
            TabIndex        =   23
            Top             =   170
            Value           =   -1  'True
            Width           =   855
         End
         Begin MSComCtl2.DTPicker dtpFim 
            Height          =   255
            Left            =   1740
            TabIndex        =   22
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   53870593
            CurrentDate     =   39736
         End
         Begin MSComCtl2.DTPicker dtpInicio 
            Height          =   255
            Left            =   285
            TabIndex        =   21
            Top             =   525
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   450
            _Version        =   393216
            Format          =   53870595
            CurrentDate     =   39736
         End
         Begin VB.OptionButton optPorPeriodo 
            Caption         =   "Por periodo"
            Height          =   255
            Left            =   2070
            TabIndex        =   20
            Top             =   170
            Width           =   1215
         End
         Begin VB.OptionButton optAtrazados 
            Caption         =   "Atrasados"
            Height          =   255
            Left            =   975
            TabIndex        =   19
            Top             =   170
            Width           =   1095
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Situação"
         Height          =   495
         Left            =   120
         TabIndex        =   14
         Top             =   240
         Width           =   3735
         Begin VB.OptionButton optSituacaoTodas 
            Caption         =   "Todas"
            Height          =   195
            Left            =   150
            TabIndex        =   17
            Top             =   240
            Value           =   -1  'True
            Width           =   855
         End
         Begin VB.OptionButton optConcluidas 
            Caption         =   "Concluídas"
            Height          =   195
            Left            =   2460
            TabIndex        =   16
            Top             =   240
            Width           =   1215
         End
         Begin VB.OptionButton optEmAnda 
            Caption         =   "Em andamento"
            Height          =   195
            Left            =   1005
            TabIndex        =   15
            Top             =   240
            Width           =   1455
         End
      End
   End
   Begin VB.Label Label4 
      Caption         =   "ODS's"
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
      TabIndex        =   75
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
      TabIndex        =   74
      Top             =   5640
      Width           =   525
   End
   Begin VB.Label lblGuiaRecusada 
      Caption         =   "Existem Guia(s) de Entrega recusada(s), clique aqui p/ visualizá-las"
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
      Height          =   450
      Left            =   9600
      TabIndex        =   54
      Top             =   7920
      Visible         =   0   'False
      Width           =   3420
   End
   Begin VB.Label lblPedidoLiberado 
      Caption         =   "Existem pedidos liberados p/ ODS, clique aqui p/ visualizá-los"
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
      Height          =   585
      Left            =   120
      TabIndex        =   12
      Top             =   7845
      Visible         =   0   'False
      Width           =   2220
   End
   Begin VB.Label Label1 
      Caption         =   "ODS"
      Height          =   255
      Left            =   2610
      TabIndex        =   11
      Top             =   7995
      Width           =   375
   End
End
Attribute VB_Name = "frmOdsListaCanceladas"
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
Dim rsCombo As ADODB.Recordset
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
    
    Screen.MousePointer = vbHourglass

    Timer2.Interval = 0
    Me.Caption = strCaptionLista
    strTitulo = ""
    strFiltro = ""
    
    If cUsuarioExterno Then
        If (cGrupoUsuario = "PRE") Then
            odsFiltro = "where " & strTipoLista
        Else
            odsFiltro = "where " & strTipoLista & " and peds='" & cGrupoUsuario & "'"
        End If
    Else
        odsFiltro = "where " & strTipoLista
    End If
    
    If optEmAnda.Value Then
        strFiltro = strFiltro & " and FECHA is null"
        strTitulo = "/Em andamento"
    End If
    If optConcluidas.Value Then
        strFiltro = strFiltro & " and FECHA is not null"
        strTitulo = strTitulo & "/Concluidas"
    End If
    
    If cboResponsavel <> "Todos" Then
        strFiltro = strFiltro & " and USERS LIKE'%" & cboResponsavel & "%'"
        strTitulo = strTitulo & "/Responsável " & cboResponsavel
    End If
    
    If cboCliente <> "Todos" Then
        strFiltro = strFiltro & " and PEDS='" & cboCliente & "'"
        strTitulo = strTitulo & "/Cliente " & cboCliente
    End If
    
    
    If cboClassificacao <> "Todos" Then
       strFiltro = strFiltro & " and [MANUTENÇÃO]='" & cboClassificacao & "'"
       strTitulo = strTitulo & "/Classificação " & cboClassificacao
    End If
    
    If cboEstrutura <> "Todos" Then
       strFiltro = strFiltro & " and usina='" & cboEstrutura & "'"
       strTitulo = strTitulo & "/Estrutura " & cboEstrutura
    End If
    
    If cboUnidade <> "Todos" Then
       strFiltro = strFiltro & " and unidade='" & cboUnidade & "'"
       strTitulo = strTitulo & "/Unidade " & cboUnidade
    End If
    
    If cboTurma <> "Todos" Then
       strFiltro = strFiltro & " and (turmasenvolvidas like'" & cboTurma & _
       "%' or turmasenvolvidas like'%" & cboTurma & "%' or turmasenvolvidas like'%" & cboTurma & "')"
       strTitulo = strTitulo & "/Turma " & cboTurma
    End If
    
    If cboImpactante <> "Todos" Then
        If cboImpactante = "em branco" Then
            strFiltro = strFiltro & " and impactante is null "
        Else
            strFiltro = strFiltro & " and impactante='" & Trim(cboImpactante) & "'"
            strTitulo = strTitulo & "/Impactante " & Trim(cboImpactante)
        End If
    End If
    
    '**************************************************************
    'Tratar datas para adequar ao padrão do sql server
        strData = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
        strDataInicio = Month(Me.dtpInicio) & "/" & Day(Me.dtpInicio) & "/" & Year(Me.dtpInicio)
        strDataFim = Month(Me.dtpFim) & "/" & Day(Me.dtpFim) & "/" & Year(Me.dtpFim)
        strDataInicioAbertura = Month(Me.dtpInicioAbertura) & "/" & Day(Me.dtpInicioAbertura) & "/" & Year(Me.dtpInicioAbertura)
        strDataFimAbertura = Month(Me.dtpFimAbertura) & "/" & Day(Me.dtpFimAbertura) & "/" & Year(Me.dtpFimAbertura)
        strDataInicioConclusao = Month(Me.dtpInicioConclusao) & "/" & Day(Me.dtpInicioConclusao) & "/" & Year(Me.dtpInicioConclusao)
        strDataFimConclusao = Month(Me.dtpFimConclusao) & "/" & Day(Me.dtpFimConclusao) & "/" & Year(Me.dtpFimConclusao)
    '***********************************************************
    
    If optAtrazados.Value Then
        strFiltro = strFiltro & " and PFECH <'" & strData & "'"
        strTitulo = strTitulo & "/Atrasados"
    End If
    
    If optPorPeriodo.Value Then
        strFiltro = strFiltro & " and PFECH >='" & strDataInicio & "' AND PFECH <='" & strDataFim & "'"
        strTitulo = strTitulo & "/Por periodo de Previsão de Conclusão de " & dtpInicio & " até " & dtpFim
    End If
    
    If optPorPeriodoAbertura.Value Then
        strFiltro = strFiltro & " and PEDD >='" & strDataInicioAbertura & "' AND PEDD <='" & strDataFimAbertura & "'"
        strTitulo = strTitulo & "/Por periodo de Abertura de " & dtpInicioAbertura & " até " & dtpFimAbertura
    End If
    
    If optProPeriodoConclusao.Value Then
        strFiltro = strFiltro & " and FECHA >='" & strDataInicioConclusao & "' AND FECHA <='" & strDataFimConclusao & "'"
        strTitulo = strTitulo & "/Por periodo de Conclusão de " & dtpInicioConclusao & " até " & dtpFimConclusao
    End If
    
    If chkSemLM Then
        strFiltro = strFiltro & " and (PEDS <> 'TST' and PEDS <> 'TSH' and PEDS<> 'TS')"
        strTitulo = strTitulo & "/sem ODS's p/TS"
    End If
    
    If chkIndisponivel Then
        strFiltro = strFiltro & " and INDISPONIVEL <> 0"
        strTitulo = strTitulo & "/Indisponivel"
    End If
    
    If chkSemPrevisao Then
        strFiltro = strFiltro & " and PFECH is null"
        strTitulo = strTitulo & "/Sem Previsão"
    End If
    
    If chkAguardandoRelatorio Then
        DataRelatorio = Month(Date - 90) & "/" & Day(Date - 90) & "/" & Year(Date - 90)
        'strFiltro = strFiltro & " and AGUARDERELATORIO <> 0 AND (FECHA >='" & DataRelatorio & "')" 'esta alteração tem que reverter em 16/09/2011
        strFiltro = strFiltro & " and AGUARDERELATORIO <> 0"
        strTitulo = strTitulo & "/Aguardando Relatório"
    End If
   
    
    odsFiltro = odsFiltro & strFiltro
    
    optOrdem(0).Value = True
    
    With rstOds
        If .State = adStateOpen Then .Close
        .Open odsCampos & odsTabela & odsFiltro & odsOrdem, cnn, adOpenStatic, adLockReadOnly
        
        Set DataGrid1.DataSource = rstOds
        Set Desc_Servico.DataSource = rstOds
        Set chkAguardando.DataSource = rstOds
        Set Check1.DataSource = rstOds
        Set FECHA.DataSource = rstOds
        Set PFECH.DataSource = rstOds
        Set Situacao.DataSource = rstOds
        Set txtClassificacao.DataSource = rstOds
        Set txtPrioridade.DataSource = rstOds
        Set txtHHUtilizadas.DataSource = rstOds
        Set txtPrevisaoHH.DataSource = rstOds
        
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
    rsRelat.Open rstOds.Source, cnn, adOpenStatic, adLockReadOnly
    rsRelat.Sort = rstOds.Sort
    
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
    
    
    Set rptRelatorioOds.DataSource = rsRelat
      
    rptRelatorioOds.Sections("section2").Controls("lblTitulo").Caption = Me.Caption & " - Ordenado por " & strOrdem
    
    rptRelatorioOds.Show vbModal
    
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
    
    optTodosPrevTerm.Value = True
    optSituacaoTodas.Value = True
    optTodasConclusao.Value = True
    optTodasAbertura.Value = True
    optOrdem(0).Value = True
    cboResponsavel.Text = "Todos"
    cboCliente.Text = "Todos"
    cboClassificacao = "Todos"
    cboEstrutura = "Todos"
    cboTurma = "Todos"
    cboImpactante = "Todos"
    chkSemLM = False
    chkIndisponivel = False
    chkAguardandoRelatorio = False

    If cUsuarioExterno Then
        odsFiltro = "where " & strTipoLista & " and peds='" & cGrupoUsuario & "'"
    Else
        odsFiltro = "where " & strTipoLista
    End If
    
    With rstOds
        If .State = adStateOpen Then .Close
        .Open odsCampos & odsTabela & odsFiltro & odsOrdem, cnn, adOpenStatic, adLockReadOnly
        Set DataGrid1.DataSource = rstOds
        Set Desc_Servico.DataSource = rstOds
        Set chkAguardando.DataSource = rstOds
        Set Check1.DataSource = rstOds
        Set FECHA.DataSource = rstOds
        Set PFECH.DataSource = rstOds
        Set Situacao.DataSource = rstOds
        Set txtClassificacao.DataSource = rstOds
        Set txtPrioridade.DataSource = rstOds
        Set txtHHUtilizadas.DataSource = rstOds
        Set txtPrevisaoHH.DataSource = rstOds
        .MoveLast
        Me.Caption = strCaptionLista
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

    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número da ODS p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        rstOds.Find "ODS ='" & cPesq & "'", , , 1
        
        If rstOds.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar a ODS " & edProcura.Text
            rstOds.MoveLast
        Else
            DataGrid1.SelBookmarks.Add rstOds.Bookmark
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
'MsgBox "A partir de 27/08/2012 as ODS's serão abertas somente a partir de pedidos de serviço." & vbCrLf & "Informações com a Area de Planejamento.", vbCritical, "Alerta"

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
    rsRelat.Open rstOds.Source, cnn, adOpenStatic, adLockReadOnly
    rsRelat.Sort = rstOds.Sort
    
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
    
    
    Set rptRelatorioOds.DataSource = rsRelat
      
    rptRelatorioOds.Sections("section2").Controls("lblTitulo").Caption = Me.Caption & " - Ordenado por " & strOrdem
    
    ImpressoraPadrao = PegaImpressoraPadrao
    MudaImpressoraPadrao ("PDFCreator")
    rptRelatorioOds.PrintReport
    Printer.EndDoc
    Unload rptRelatorioOds
    'rptRelatorioOds.Show vbModal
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

    rstOds.MoveFirst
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
    Set oObjeto = rstOds

    frmFiltro.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    If rstOds.AbsolutePosition <> 1 Then
        rstOds.MovePrevious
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

    If rstOds.AbsolutePosition <> rstOds.RecordCount Then
        rstOds.MoveNext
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

    rstOds.MoveLast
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

    cOperacao = "Visualizar"
    frmOdsVisual.Show vbModal, Me
    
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

Private Sub cboClassificacao_DropDown()
On Error GoTo Errado

    'Preenche combos
    Set rsCombo = New ADODB.Recordset
     'Preeche combo classificação
    With rsCombo
        .Open "select distinct [MANUTENÇÃO] as classificacao " & odsTabela & odsFiltro & " order by classificacao", cnn, adOpenStatic, adLockReadOnly
        cboClassificacao.Clear
        Do While Not .EOF
            If Not IsNull(!Classificacao) Then
                cboClassificacao.AddItem !Classificacao
            End If
            .MoveNext
        Loop
        .Close
        cboClassificacao.AddItem "Todos"
        
        cboClassificacao = "Todos"
    End With
    Set rsCombo = Nothing

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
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

Private Sub cboCliente_DropDown()
On Error GoTo Errado

    Set rsCombo = New ADODB.Recordset
    
    With rsCombo
      'Preeche combo CLIENTE
        .Open "select distinct PEDS " & odsTabela & odsFiltro & " order by PEDS", cnn, adOpenStatic, adLockReadOnly
        cboCliente.Clear
        Do While Not .EOF
            If Not IsNull(!peds) Then
                cboCliente.AddItem !peds
            End If
            .MoveNext
        Loop
        .Close
        cboCliente.AddItem "Todos"
        cboCliente = "Todos"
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

    Set rsCombo = New ADODB.Recordset
    With rsCombo
         'Preeche combo estrutura
        .Open "select distinct usina as usina " & odsTabela & odsFiltro & " order by usina", cnn, adOpenStatic, adLockReadOnly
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

Private Sub cboImpactante_Click()

    btnAplicarFiltro_Click

End Sub

'Private Sub cboEstrutura_Validate(Cancel As Boolean)
'On Error GoTo Errado
'Dim rsCombo As New ADODB.Recordset
'
'     'Preeche combo unidade
'        If cboEstrutura <> "Todos" Then
'            With rsCombo
'            rsCombo.Open "select distinct unidade as unidade from ODS where usina='" & cboEstrutura & "' order by unidade", cnn, adOpenStatic, adLockReadOnly
'            cboUnidade.Clear
'            Do While Not .EOF
'                If Not IsNull(!unidade) Then
'                    cboUnidade.AddItem !unidade
'                End If
'                .MoveNext
'            Loop
'            .Close
'            cboUnidade.AddItem "Todos"
'            End With
'            cboUnidade = "Todos"
'        Else
'            With rsCombo
'            rsCombo.Open "select distinct unidade as unidade from ODS order by unidade", cnn, adOpenStatic, adLockReadOnly
'            cboUnidade.Clear
'            Do While Not .EOF
'                If Not IsNull(!unidade) Then
'                    cboUnidade.AddItem !unidade
'                End If
'                .MoveNext
'            Loop
'            .Close
'            cboUnidade.AddItem "Todos"
'            End With
'            cboUnidade = "Todos"
'
'        End If
'
'Exit_SemErro:
'    Exit Sub
'Errado:
'    MsgBox Err.Description
'    Resume Exit_SemErro
'
'
'End Sub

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

Private Sub cboResponsavel_DropDown()
On Error GoTo Errado

    Set rsCombo = New ADODB.Recordset
    With rsCombo
         'Preeche combo estrutura
        .Open "select distinct ARQUIVO as ARQUIVO " & odsTabela & odsFiltro & " order by ARQUIVO", cnn, adOpenStatic, adLockReadOnly
        cboResponsavel.Clear
        Do While Not .EOF
            If Not IsNull(!ARQUIVO) Then
                cboResponsavel.AddItem !ARQUIVO
            End If
            .MoveNext
        Loop
        .Close
        cboResponsavel.AddItem "Todos"
        cboResponsavel = "Todos"
    End With
    
    Set rsCombo = Nothing

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub

Private Sub cboTurma_Click()

    btnAplicarFiltro_Click

End Sub

Private Sub cboTurma_DropDown()
On Error GoTo Errado

    Set rsCombo = New ADODB.Recordset
    With rsCombo
      'Preeche combo turmas
    .Open "select turma from turmas order by turma", cnn, adOpenStatic, adLockReadOnly
    cboTurma.Clear
    Do While Not .EOF
        If Not IsNull(!Turma) Then
            cboTurma.AddItem !Turma
        End If
        .MoveNext
    Loop
    .Close
    cboTurma.AddItem "Todos"
    cboTurma = "Todos"
    End With
    
    Set rsCombo = Nothing
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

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
Private Sub cboUnidade_DropDown()
On Error GoTo Errado

    Set rsCombo = New ADODB.Recordset
    With rsCombo
     'Preeche combo unidade
    .Open "select distinct unidade as unidade " & odsTabela & odsFiltro & " order by unidade", cnn, adOpenStatic, adLockReadOnly
    cboUnidade.Clear
    Do While Not .EOF
        If Not IsNull(!unidade) Then
            cboUnidade.AddItem !unidade
        End If
        .MoveNext
    Loop
    .Close
    cboUnidade.AddItem "Todos"
    cboUnidade = "Todos"
    End With
    Set rsCombo = Nothing

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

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

Private Sub chkSemPrevisao_Click()
On Error GoTo Errado

    If Not booLimpar Then btnAplicarFiltro_Click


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
Dim rstVerifica As ADODB.Recordset
    'tempo1! = Timer
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    
    Me.Caption = strCaptionLista
    
    'Verificações gerais
    Set rstVerifica = New ADODB.Recordset
    With rstVerifica
    'Verifico os Pedidos p/ saber se há Pedidos Liberados liberadas
        .Open "SELECT * FROM pedidoslt WHERE (LIBERADO = 1 AND (ODS_GERADA IS NULL)) and (recusado <> 1) ORDER BY PEDIDO", cnn, adOpenStatic, adLockReadOnly
        If .RecordCount > 0 Then Timer1.Interval = 1000
        .Close
        
    'verifico se existem guias de entrega recusadas
        .Open "select * from ods where recusada <> 0 and relemitido <> 0", cnn, adOpenStatic, adLockReadOnly
        If .RecordCount > 0 Then Timer3.Interval = 1000
        .Close
    End With
    Set rstVerifica = Nothing
    
    'abrir recordset odses
    odsCampos = "Select * "
    
    If strLocal = "Henry Borden" Then
        odsTabela = "from viewOdsHB "
    Else
        odsTabela = "from ods "
    End If
    
    If cUsuarioExterno Then
        If (cGrupoUsuario = "PRE") Then
            odsFiltro = "where " & strTipoLista
        Else
            odsFiltro = "where " & strTipoLista & " and peds='" & cGrupoUsuario & "'"
        End If
    Else
        odsFiltro = "where " & strTipoLista
    End If
        
    odsOrdem = " order by ods"
    
    Set rstOds = New ADODB.Recordset
    
    With rstOds
        .CursorLocation = adUseClient
        .Open odsCampos & odsTabela & odsFiltro & odsOrdem, cnn, adOpenStatic, adLockReadOnly
        .MoveLast
        Text1.Text = .RecordCount
        edProcura.Text = !ODS
        cFiltroOriginal = .Source
    End With
   
    Set DataGrid1.DataSource = rstOds
    Set Desc_Servico.DataSource = rstOds
    Set chkAguardando.DataSource = rstOds
    Set Check1.DataSource = rstOds
    Set FECHA.DataSource = rstOds
    Set PFECH.DataSource = rstOds
    Set Situacao.DataSource = rstOds
    Set txtClassificacao.DataSource = rstOds
    Set txtPrioridade.DataSource = rstOds
    Set txtHHUtilizadas.DataSource = rstOds
    Set txtPrevisaoHH.DataSource = rstOds
   
    
    Frame5.Height = 495
    dtpInicio.Value = Date
    dtpFim.Value = Date
    
    Frame8.Height = 495
    dtpInicioAbertura.Value = Date
    dtpFimAbertura.Value = Date
    
    Frame11.Height = 495
    dtpInicioConclusao.Value = Date
    dtpFimConclusao.Value = Date
    
    btnNovoReg.Enabled = cPlanejamento
    btnAlterar.Enabled = (Not cUsuarioExterno Or cPlanejamento)
    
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
    
    rstOds.Close
    Set rstOds = Nothing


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

With rstOds
    Select Case Index
        Case Is = 0
            .Sort = "ODS"
        Case Is = 1
            .Sort = "ARQUIVO"
        Case Is = 2
            .Sort = "PEDS"
        Case Is = 3
            .Sort = "PEDD"
        Case Is = 4
            .Sort = "PFECH"
        Case Is = 5
            .Sort = "USINA"
        Case Is = 6
            .Sort = "FECHA"
        Case Is = 7
            .Sort = "TURMASENVOLVIDAS"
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
