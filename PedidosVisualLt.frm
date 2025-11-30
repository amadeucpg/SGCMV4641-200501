VERSION 5.00
Begin VB.Form frmPedidosVisualLt 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pedidos"
   ClientHeight    =   7200
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11910
   Icon            =   "PedidosVisualLt.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   11910
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      Caption         =   "Informações sobre a ODS gerada"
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
      Left            =   480
      TabIndex        =   56
      Top             =   4080
      Width           =   11055
      Begin VB.TextBox txtConcluidaOds 
         Alignment       =   2  'Center
         DataField       =   "FECHA"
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
         Left            =   9120
         Locked          =   -1  'True
         TabIndex        =   62
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtRelatorioOds 
         DataField       =   "RELATÓRIO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   61
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   840
         Width           =   6135
      End
      Begin VB.TextBox txtSituacaoOds 
         DataField       =   "SITUAÇÃO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   795
         Left            =   6375
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   60
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   840
         Width           =   4200
      End
      Begin VB.TextBox txtPrevIniOds 
         Alignment       =   2  'Center
         DataField       =   "PROGR INÍCIO"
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
         Left            =   3480
         Locked          =   -1  'True
         TabIndex        =   59
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   210
         Width           =   1455
      End
      Begin VB.TextBox txtPrevTermOds 
         Alignment       =   2  'Center
         DataField       =   "pfech"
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
         Left            =   6480
         Locked          =   -1  'True
         TabIndex        =   58
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   210
         Width           =   1455
      End
      Begin VB.TextBox txtOdsGerada 
         Alignment       =   2  'Center
         DataField       =   "ods_gerada"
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
         Left            =   720
         Locked          =   -1  'True
         TabIndex        =   57
         TabStop         =   0   'False
         Top             =   210
         Width           =   1215
      End
      Begin VB.Label Label27 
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
         Left            =   8160
         TabIndex        =   68
         Top             =   270
         Width           =   975
      End
      Begin VB.Label Label25 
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
         Left            =   180
         TabIndex        =   67
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label24 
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
         Left            =   6375
         TabIndex        =   66
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label23 
         Caption         =   "Previsão inicio"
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
         Left            =   2160
         TabIndex        =   65
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label22 
         Caption         =   "Previsão termino"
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
         Left            =   5040
         TabIndex        =   64
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label26 
         Caption         =   "ODS"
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
         Left            =   240
         TabIndex        =   63
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.TextBox txtHoraPedido 
      Alignment       =   2  'Center
      DataField       =   "horapedido"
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
      Left            =   2040
      Locked          =   -1  'True
      TabIndex        =   54
      TabStop         =   0   'False
      Top             =   840
      Width           =   1095
   End
   Begin VB.Frame FrameVisto 
      Height          =   495
      Left            =   480
      TabIndex        =   51
      Top             =   5895
      Width           =   11055
      Begin VB.Label lblVisto 
         AutoSize        =   -1  'True
         Caption         =   "Não tem previsão"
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
         TabIndex        =   52
         Top             =   120
         Width           =   1500
      End
   End
   Begin VB.CheckBox chkVisto 
      Caption         =   "Analizado pela manutenção"
      DataField       =   "visto"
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
      Height          =   360
      Left            =   8640
      TabIndex        =   50
      Top             =   6600
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox Text2 
      DataField       =   "RELATORIO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   480
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   48
      Top             =   4320
      Width           =   11055
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      DataField       =   "ORIGEM"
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
      Left            =   6360
      Locked          =   -1  'True
      TabIndex        =   46
      TabStop         =   0   'False
      Top             =   3000
      Width           =   2055
   End
   Begin VB.Frame Frame3 
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   2895
      TabIndex        =   37
      Top             =   6600
      Width           =   5400
      Begin VB.CommandButton btnCriaODS 
         Height          =   495
         Left            =   4305
         Picture         =   "PedidosVisualLt.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   69
         ToolTipText     =   "Cria ODS"
         Top             =   0
         Width           =   495
      End
      Begin VB.CommandButton btnImprimir 
         Height          =   495
         Left            =   1830
         Picture         =   "PedidosVisualLt.frx":0C18
         Style           =   1  'Graphical
         TabIndex        =   53
         ToolTipText     =   "Imprimir este pedido"
         Top             =   0
         Width           =   495
      End
      Begin VB.CommandButton btnLocalizar 
         Height          =   495
         Left            =   1335
         Picture         =   "PedidosVisualLt.frx":1282
         Style           =   1  'Graphical
         TabIndex        =   44
         ToolTipText     =   "Pesquisa código"
         Top             =   0
         Width           =   495
      End
      Begin VB.TextBox edProcura 
         Height          =   285
         Left            =   585
         TabIndex        =   43
         Top             =   0
         Width           =   735
      End
      Begin VB.CommandButton btnSair 
         Height          =   495
         Left            =   4800
         Picture         =   "PedidosVisualLt.frx":13F4
         Style           =   1  'Graphical
         TabIndex        =   42
         ToolTipText     =   "Sai"
         Top             =   0
         Width           =   495
      End
      Begin VB.CommandButton btnUltimoReg 
         Height          =   495
         Left            =   3810
         Picture         =   "PedidosVisualLt.frx":14F6
         Style           =   1  'Graphical
         TabIndex        =   41
         ToolTipText     =   "Último pedido"
         Top             =   0
         Width           =   495
      End
      Begin VB.CommandButton btnAvancaReg 
         Height          =   495
         Left            =   3315
         Picture         =   "PedidosVisualLt.frx":15F8
         Style           =   1  'Graphical
         TabIndex        =   40
         ToolTipText     =   "Avança um pedido"
         Top             =   0
         Width           =   495
      End
      Begin VB.CommandButton btnVoltaReg 
         Height          =   495
         Left            =   2820
         Picture         =   "PedidosVisualLt.frx":176A
         Style           =   1  'Graphical
         TabIndex        =   39
         ToolTipText     =   "Volta um pedido"
         Top             =   0
         Width           =   495
      End
      Begin VB.CommandButton btnPrimeiroReg 
         Height          =   495
         Left            =   2325
         Picture         =   "PedidosVisualLt.frx":18DC
         Style           =   1  'Graphical
         TabIndex        =   38
         ToolTipText     =   "Primeiro pedido"
         Top             =   0
         Width           =   495
      End
      Begin VB.Label lblDepPedido 
         Caption         =   "Pedido"
         Height          =   375
         Left            =   0
         TabIndex        =   45
         Top             =   0
         Width           =   540
      End
   End
   Begin VB.TextBox txtDatarr 
      Alignment       =   2  'Center
      DataField       =   "datarr"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   9120
      Locked          =   -1  'True
      TabIndex        =   35
      TabStop         =   0   'False
      Top             =   3660
      Width           =   2055
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datas desejadas"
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
      Left            =   480
      TabIndex        =   30
      Top             =   3360
      Width           =   8175
      Begin VB.TextBox txtDatapt 
         Alignment       =   2  'Center
         DataField       =   "datapt"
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
         Left            =   6480
         Locked          =   -1  'True
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   240
         Width           =   1455
      End
      Begin VB.TextBox txtDatapi 
         Alignment       =   2  'Center
         DataField       =   "datapi"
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
         Left            =   2400
         Locked          =   -1  'True
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label17 
         Caption         =   "Data prevista para termino"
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
         Left            =   4080
         TabIndex        =   34
         Top             =   270
         Width           =   2295
      End
      Begin VB.Label Label16 
         Caption         =   "Data prevista para inicio"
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
         TabIndex        =   32
         Top             =   270
         Width           =   2175
      End
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Necessita aquisição de material"
      DataField       =   "liberado"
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
      Height          =   360
      Left            =   0
      TabIndex        =   29
      Top             =   6480
      Visible         =   0   'False
      Width           =   2655
   End
   Begin VB.TextBox txtClassificacao 
      Alignment       =   2  'Center
      DataField       =   "classificacao"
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
      Left            =   3480
      Locked          =   -1  'True
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   3000
      Width           =   2055
   End
   Begin VB.TextBox txtPrioridade 
      Alignment       =   2  'Center
      DataField       =   "prioridade"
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
      Left            =   480
      Locked          =   -1  'True
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   3000
      Width           =   2175
   End
   Begin VB.TextBox txtSituacao 
      DataField       =   "situacao"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   7088
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   2040
      Width           =   4455
   End
   Begin VB.TextBox txtDescricao 
      DataField       =   "descricao"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   480
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   2040
      Width           =   6255
   End
   Begin VB.TextBox txtEstrutura 
      Alignment       =   2  'Center
      DataField       =   "estrutura"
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
      Left            =   10320
      Locked          =   -1  'True
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   6840
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.TextBox txtUnidade 
      Alignment       =   2  'Center
      DataField       =   "unidade"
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
      Left            =   480
      Locked          =   -1  'True
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   1440
      Width           =   2655
   End
   Begin VB.TextBox txtEquipamento 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      DataField       =   "equipamento"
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
      Left            =   4815
      Locked          =   -1  'True
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   1440
      Width           =   6735
   End
   Begin VB.TextBox txtCodEquip 
      Alignment       =   2  'Center
      DataField       =   "cod_equipa"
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
      Left            =   3285
      Locked          =   -1  'True
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   1440
      Width           =   1455
   End
   Begin VB.TextBox txtRamal 
      Alignment       =   2  'Center
      DataField       =   "ramal"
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
      Left            =   10575
      Locked          =   -1  'True
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   840
      Width           =   975
   End
   Begin VB.TextBox txtTelefone 
      Alignment       =   2  'Center
      DataField       =   "telefone"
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
      Left            =   9165
      Locked          =   -1  'True
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   840
      Width           =   1335
   End
   Begin VB.TextBox txtInformacao 
      Alignment       =   2  'Center
      DataField       =   "informacao"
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
      Left            =   4635
      Locked          =   -1  'True
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   840
      Width           =   4455
   End
   Begin VB.TextBox txtAreaAcionada 
      Alignment       =   2  'Center
      DataField       =   "areaacionada"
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
      Left            =   3240
      Locked          =   -1  'True
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox txtEmissao 
      Alignment       =   2  'Center
      DataField       =   "emissao"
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
      Left            =   488
      Locked          =   -1  'True
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   840
      Width           =   1455
   End
   Begin VB.TextBox txtPedido 
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1808
      Locked          =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   225
      Width           =   975
   End
   Begin VB.Label Label21 
      Caption         =   "Horário"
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
      Left            =   2265
      TabIndex        =   55
      Top             =   600
      Width           =   855
   End
   Begin VB.Label Label20 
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
      Left            =   480
      TabIndex        =   49
      Top             =   4080
      Width           =   1455
   End
   Begin VB.Label Label19 
      Caption         =   "Origem do serviço"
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
      Left            =   6405
      TabIndex        =   47
      Top             =   2760
      Width           =   1575
   End
   Begin VB.Label Label18 
      Caption         =   "Data da conclusão"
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
      Left            =   9120
      TabIndex        =   36
      Top             =   3360
      Width           =   1695
   End
   Begin VB.Label Label15 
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
      Left            =   3480
      TabIndex        =   28
      Top             =   2760
      Width           =   1335
   End
   Begin VB.Label Label14 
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
      Left            =   480
      TabIndex        =   27
      Top             =   2760
      Width           =   1455
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      Caption         =   "Situação/Observações"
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
      Left            =   7095
      TabIndex        =   24
      Top             =   1800
      Width           =   1965
   End
   Begin VB.Label Label8 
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
      Height          =   255
      Left            =   540
      TabIndex        =   22
      Top             =   1800
      Width           =   1335
   End
   Begin VB.Label Label12 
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
      Left            =   10320
      TabIndex        =   20
      Top             =   6600
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Label Label11 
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
      Left            =   480
      TabIndex        =   19
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Label Label10 
      Caption         =   "Equipamento"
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
      Left            =   4920
      TabIndex        =   18
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Label Label9 
      Caption         =   "Cod.Equip."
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
      Left            =   3360
      TabIndex        =   17
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Label Label7 
      Caption         =   "Ramal"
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
      Left            =   10815
      TabIndex        =   12
      Top             =   600
      Width           =   855
   End
   Begin VB.Label Label6 
      Caption         =   "Telefone"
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
      Left            =   9255
      TabIndex        =   10
      Top             =   600
      Width           =   1215
   End
   Begin VB.Label Label5 
      Caption         =   "Informação"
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
      Left            =   4695
      TabIndex        =   8
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label4 
      Caption         =   "Area acionada"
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
      Left            =   3255
      TabIndex        =   5
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "Data de emissão"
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
      Left            =   495
      TabIndex        =   4
      Top             =   600
      Width           =   1455
   End
   Begin VB.Label Label2 
      Caption         =   "Visualização de pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4515
      TabIndex        =   2
      Top             =   0
      Width           =   3375
   End
   Begin VB.Label Label1 
      Caption         =   "Pedido nº"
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
      Left            =   495
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmPedidosVisualLt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rstOdsGerada As New ADODB.Recordset

Private Sub btnCriaODS_Click()
On Error GoTo Err_Sub

    If rstPedidos!visto.Value = 0 Then
        MsgBox "Este pedido não está aprovado p/ ser criada ODS"
        Exit Sub
    End If
    
    
    If IsNull(rstPedidos!ods_gerada.Value) Then
            cOperacao = "Incluir"
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            
            If MsgBox("Você deseja realmente criar uma ODS com base no PEDIDO n° " & rstPedidos!pedido & " ?", vbOKCancel, "Atenção!") = vbCancel Then
                Screen.MousePointer = vbDefault 'vbDefault vbHourglass
                Exit Sub
            End If
            
            'Grava os dados do cabeçalho da ODS
            With rstPedidos
                frmOdsVisual.Adodc1.Recordset.Fields("PEDN") = !pedido
                
                frmOdsVisual.Adodc1.Recordset.Fields("PIC") = !datapi.Value
                frmOdsVisual.Adodc1.Recordset.Fields("PFECH").Value = !DATAPT.Value
                
                If !Situacao.Value = "" Then
                    frmOdsVisual.Adodc1.Recordset.Fields("DESC1").Value = !descricao.Value
                Else
                    frmOdsVisual.Adodc1.Recordset.Fields("DESC1").Value = !descricao.Value & vbCrLf & "OBSERVAÇÕES:- " & !Situacao.Value
                End If
                
                frmOdsVisual.Adodc1.Recordset.Fields("MANUTENÇÃO").Value = !Classificacao.Value
                frmOdsVisual.Adodc1.Recordset.Fields("CLIENTE").Value = "EMAE"
                frmOdsVisual.Adodc1.Recordset.Fields("ARQUIVO").Value = !areaacionada.Value
                frmOdsVisual.Adodc1.Recordset.Fields("PEDS").Value = !DEPTOSOLICITANTE.Value
                frmOdsVisual.Adodc1.Recordset.Fields("INFORMAÇÃO").Value = !informacao.Value
                frmOdsVisual.Adodc1.Recordset.Fields("TELE").Value = !telefone.Value
                frmOdsVisual.Adodc1.Recordset.Fields("RAMAL").Value = !ramal.Value
                frmOdsVisual.Adodc1.Recordset.Fields("PRIORIDADE").Value = !Prioridade.Value
                frmOdsVisual.Adodc1.Recordset.Fields("USINA").Value = !estrutura.Value
                frmOdsVisual.Adodc1.Recordset.Fields("UNIDADE").Value = !unidade.Value
                frmOdsVisual.Adodc1.Recordset.Fields("COD_EQUIP").Value = !COD_EQUIPA.Value
                frmOdsVisual.Adodc1.Recordset.Fields("EQUIPAMENTO").Value = !equipamento.Value
                'frmOdsVisual.Adodc1.Recordset.Fields("DISPONIVEL").Value = !DISPONIVEL.Value
            End With
            Screen.MousePointer = vbDefault 'vbDefault vbHourglass
            frmOdsVisual.Show vbModal, Me
    Else
        MsgBox "Desculpe-me, mas esse pedido já foi convertido em ODS"
    End If
    
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    Unload Me
    
Exit_Sub:
    Exit Sub

Err_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    MsgBox Err.Description
    Resume Exit_Sub

End Sub

Private Sub btnImprimir_Click()
On Error GoTo Errado

        rsRelat.Open "select * from PedidosTermo where PEDIDO=" & rstPedidos!pedido & " and deptosolicitante='" & cGrupoUsuario & "'", cnn, adOpenKeyset, adLockOptimistic
            If Not rsRelat.EOF Then
                
                Set rptPedidoServico.DataSource = rsRelat
                
                rptPedidoServico.Show vbModal, Me
                
            End If
        rsRelat.Close

    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVerDetalPrevMO_Click()
On Error GoTo Errado

    rstPrevMO.Open "Select * from prevmotermo where pedidonum=" & rstPedidos!pedido, cnn, adOpenKeyset, adLockOptimistic
    frmPrevisaoMO.lblPedidoNum.Caption = rstPedidos!pedido
    Set frmPrevisaoMO.DataGrid1.DataSource = rstPrevMO
    
    frmPrevisaoMO.Show vbModal, Me
        

    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVerDetalRealMO_Click()
On Error GoTo Errado

    rstAlocaMO.Open "Select * from alocaMOTermo where pedido=" & rstPedidos!pedido & " order by data", cnn, adOpenKeyset, adLockOptimistic
    frmAlocacaoMO.lblPedidoNum.Caption = rstPedidos!pedido
    Set frmAlocacaoMO.DataGrid1.DataSource = rstAlocaMO
    
    frmAlocacaoMO.Show vbModal, Me


    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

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

Private Sub btnLocalizar_Click()
On Error GoTo Err_btnLocalizarReg_Click
    Dim cPesq As String
    
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Pedido p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
        rstPedidos.MoveFirst
       rstPedidos.Find ("Pedido ='" & cPesq & "'")
        
        If rstPedidos.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Pedido " & edProcura.Text
            rstPedidos.MoveFirst
            Exit Sub
        End If
        
        Call OdsGerada
'        Call PrevisaoMO
'        Call AlocaMO
        
        VerificaAprovacao

    End If
    
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub OdsGerada()

    If Not IsNull(rstPedidos!ods_gerada) Then
        With rstOdsGerada
            If .State = adStateOpen Then .Close
            .CursorLocation = adUseClient
            .Open "Select pedd,[PROGR INÍCIO],PFECH,FECHA,SITUAÇÃO,RELATÓRIO FROM ODS" & _
            " WHERE ODS=" & rstPedidos!ods_gerada, cnn, adOpenStatic, adLockReadOnly
        End With
    End If
    
    Dim objObjeto As Object

    For Each objObjeto In Me.Controls
        If objObjeto.Tag = 0 Then
            Set objObjeto.DataSource = Nothing
            Set objObjeto.DataSource = rstOdsGerada
        End If
    Next
    
    Frame2.Visible = Not IsNull(rstPedidos!ods_gerada)
    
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

Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    rstPedidos.MovePrevious

    If rstPedidos.BOF Then
        rstPedidos.MoveFirst
        btnPrimeiroReg.Enabled = False
        btnVoltaReg.Enabled = False
    End If
    
    Call OdsGerada
'    Call PrevisaoMO
'    Call AlocaMO
    
    VerificaAprovacao

    edProcura = rstPedidos!pedido

    btnAvancaReg.Enabled = True
    btnUltimoReg.Enabled = True
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Errado
    rstPedidos.MoveNext

    If rstPedidos.EOF Then
        rstPedidos.MoveLast
        btnUltimoReg.Enabled = False
        btnAvancaReg.Enabled = False
    End If
    
    Call OdsGerada
'    Call PrevisaoMO
'    Call AlocaMO
    
    VerificaAprovacao

    edProcura = rstPedidos!pedido

    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True
 
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstPedidos.MoveLast
    
    Call OdsGerada
'    Call PrevisaoMO
'    Call AlocaMO
    
    VerificaAprovacao

    edProcura = rstPedidos!pedido
        
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True
    btnUltimoReg.Enabled = False
    
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstPedidos.MoveFirst
    
    Call OdsGerada
'    Call PrevisaoMO
'    Call AlocaMO
    
    VerificaAprovacao
    
    
    edProcura = rstPedidos!pedido
    
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
    btnUltimoReg.Enabled = True
    btnPrimeiroReg.Enabled = False
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub Form_Load()
On Error GoTo Errado

    Call VinculaCampos(rstPedidos, frmPedidosVisualLt)
    edProcura = rstPedidos!pedido
    Call OdsGerada
    
    btnCriaODS.Enabled = cPlanejamento
    
    VerificaAprovacao
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    If rstOdsGerada.State = adStateOpen Then rstOdsGerada.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub txtEquipamento_DblClick()
On Error GoTo Errado

    frmDetalheEquipamentoLt.Show vbModal, Me
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Sub VerificaAprovacao()

    If chkVisto Then
        lblVisto.Caption = "Aprovado e enviado em " & rstPedidos!DATA_VISTO & " por " & rstPedidos!VISTO_POR
    Else
        lblVisto.Caption = "Este pedido ainda não foi aprovado."
    End If

End Sub
