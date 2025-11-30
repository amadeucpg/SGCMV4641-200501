VERSION 5.00
Begin VB.Form frmPedidosVisual 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pedidos"
   ClientHeight    =   7200
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11910
   Icon            =   "PedidosVisual.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   11910
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtTratamento 
      DataField       =   "Tratamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   555
      Left            =   3240
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   75
      TabStop         =   0   'False
      Top             =   2640
      Width           =   8295
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
      DataField       =   "HoraPedido"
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
      TabIndex        =   63
      TabStop         =   0   'False
      Top             =   720
      Width           =   1095
   End
   Begin VB.TextBox txtDataLiberacao 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "DataLiberacao"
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
      Left            =   2520
      Locked          =   -1  'True
      TabIndex        =   60
      Top             =   4065
      Width           =   1455
   End
   Begin VB.TextBox txtLiberadoPor 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "LiberadoPor"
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
      Left            =   4920
      Locked          =   -1  'True
      TabIndex        =   59
      Top             =   4065
      Width           =   5415
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      DataField       =   "deptosolicitante"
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
      Left            =   495
      Locked          =   -1  'True
      TabIndex        =   57
      TabStop         =   0   'False
      Top             =   1320
      Width           =   975
   End
   Begin VB.Frame Frame3 
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   600
      TabIndex        =   47
      Top             =   6600
      Width           =   10800
      Begin VB.CommandButton btnAlterarArea 
         Caption         =   "Alterar Area Acionada"
         Height          =   495
         Left            =   1335
         TabIndex        =   67
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton btnImprimirPedido 
         Caption         =   "Imprimir pedido"
         Height          =   495
         Left            =   0
         TabIndex        =   66
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton btnRecusarPedido 
         Caption         =   "Recusar Pedido"
         Height          =   495
         Left            =   2670
         TabIndex        =   65
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton btnCriaODS 
         Height          =   375
         Left            =   8730
         Picture         =   "PedidosVisual.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   56
         ToolTipText     =   "Cria ODS"
         Top             =   0
         Width           =   375
      End
      Begin VB.CommandButton btnLocalizar 
         Height          =   375
         Left            =   6855
         Picture         =   "PedidosVisual.frx":0C18
         Style           =   1  'Graphical
         TabIndex        =   54
         ToolTipText     =   "Pesquisa código"
         Top             =   0
         Width           =   375
      End
      Begin VB.TextBox edProcura 
         Height          =   285
         Left            =   6105
         TabIndex        =   53
         Top             =   0
         Width           =   735
      End
      Begin VB.CommandButton btnSair 
         Height          =   375
         Left            =   9105
         Picture         =   "PedidosVisual.frx":0D8A
         Style           =   1  'Graphical
         TabIndex        =   52
         ToolTipText     =   "Sai"
         Top             =   0
         Width           =   375
      End
      Begin VB.CommandButton btnUltimoReg 
         Height          =   375
         Left            =   8355
         Picture         =   "PedidosVisual.frx":0E8C
         Style           =   1  'Graphical
         TabIndex        =   51
         ToolTipText     =   "Último registro"
         Top             =   0
         Width           =   375
      End
      Begin VB.CommandButton btnAvancaReg 
         Height          =   375
         Left            =   7980
         Picture         =   "PedidosVisual.frx":0F8E
         Style           =   1  'Graphical
         TabIndex        =   50
         ToolTipText     =   "Avança um registro"
         Top             =   0
         Width           =   375
      End
      Begin VB.CommandButton btnVoltaReg 
         Height          =   375
         Left            =   7605
         Picture         =   "PedidosVisual.frx":1100
         Style           =   1  'Graphical
         TabIndex        =   49
         ToolTipText     =   "Volta um registro"
         Top             =   0
         Width           =   375
      End
      Begin VB.CommandButton btnPrimeiroReg 
         Height          =   375
         Left            =   7230
         Picture         =   "PedidosVisual.frx":1272
         Style           =   1  'Graphical
         TabIndex        =   48
         ToolTipText     =   "Primeiro registro"
         Top             =   0
         Width           =   375
      End
      Begin VB.Label lblDepPedido 
         Caption         =   "Pedido"
         Height          =   375
         Left            =   5520
         TabIndex        =   55
         Top             =   0
         Width           =   540
      End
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
      Left            =   4200
      TabIndex        =   29
      Top             =   3360
      Width           =   7335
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
         Left            =   6000
         Locked          =   -1  'True
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   240
         Width           =   1215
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
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   240
         Width           =   1215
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
         Left            =   3720
         TabIndex        =   33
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
         TabIndex        =   31
         Top             =   270
         Width           =   2175
      End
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
      Left            =   2355
      Locked          =   -1  'True
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   3600
      Width           =   1695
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
      Top             =   3600
      Width           =   1815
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
      Left            =   7095
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   1920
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
      Top             =   1920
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
      Left            =   1800
      Locked          =   -1  'True
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   1320
      Width           =   975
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
      Left            =   2955
      Locked          =   -1  'True
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   1320
      Width           =   975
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
      Left            =   5520
      Locked          =   -1  'True
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   1320
      Width           =   6015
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
      Left            =   4005
      Locked          =   -1  'True
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   1320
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
      Left            =   10560
      Locked          =   -1  'True
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   720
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
      Left            =   9240
      Locked          =   -1  'True
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   720
      Width           =   1215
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
      Left            =   5325
      Locked          =   -1  'True
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   720
      Width           =   3855
   End
   Begin VB.TextBox txtAreaAcionada 
      Alignment       =   2  'Center
      DataField       =   "areaacionada"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   360
      Left            =   3585
      Locked          =   -1  'True
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   720
      Width           =   1335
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
      Left            =   495
      Locked          =   -1  'True
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   720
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
      Height          =   360
      Left            =   1808
      Locked          =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   105
      Width           =   975
   End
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
      Height          =   1935
      Left            =   480
      TabIndex        =   34
      Top             =   4440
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
         TabIndex        =   45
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
         Height          =   1035
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   42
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
         Height          =   1035
         Left            =   6375
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   41
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   840
         Width           =   4575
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
         Left            =   3360
         Locked          =   -1  'True
         TabIndex        =   38
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   240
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
         TabIndex        =   37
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
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   210
         Width           =   1215
      End
      Begin VB.Label Label24 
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
         TabIndex        =   46
         Top             =   270
         Width           =   975
      End
      Begin VB.Label Label23 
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
         TabIndex        =   44
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label22 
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
         TabIndex        =   43
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label21 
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
         TabIndex        =   40
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label20 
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
         TabIndex        =   39
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label19 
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
         TabIndex        =   36
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.Frame framePedidoRecusado 
      Height          =   1935
      Left            =   120
      TabIndex        =   68
      Top             =   5280
      Visible         =   0   'False
      Width           =   10935
      Begin VB.TextBox txtMotivo 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         DataField       =   "Motivo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   1215
         Left            =   840
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   74
         Tag             =   "Rec"
         Top             =   600
         Width           =   9975
      End
      Begin VB.TextBox txtResponsavelRecusa 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "Nome"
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
         Left            =   6120
         Locked          =   -1  'True
         TabIndex        =   72
         Tag             =   "Rec"
         Top             =   225
         Width           =   4560
      End
      Begin VB.TextBox txtDataRecusa 
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "Data"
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
         Left            =   3615
         Locked          =   -1  'True
         TabIndex        =   70
         Tag             =   "Rec"
         Top             =   225
         Width           =   1320
      End
      Begin VB.Label Label29 
         Caption         =   "Motivo:"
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
         TabIndex        =   73
         Top             =   600
         Width           =   615
      End
      Begin VB.Label Label28 
         Caption         =   "Por:"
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
         TabIndex        =   71
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label18 
         Caption         =   "Pedido recusado pela Manutenção em:"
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
         TabIndex        =   69
         Top             =   240
         Width           =   3375
      End
   End
   Begin VB.Label Label30 
      Caption         =   "Tratamento dado pelo Planejamento da Manutenção:"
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
      Left            =   495
      TabIndex        =   76
      Top             =   2760
      Width           =   2640
   End
   Begin VB.Label Label3 
      Caption         =   "Hora"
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
      Left            =   2160
      TabIndex        =   64
      Top             =   480
      Width           =   735
   End
   Begin VB.Label Label27 
      Caption         =   "Enviado para o LM em:"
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
      TabIndex        =   62
      Top             =   4080
      Width           =   2055
   End
   Begin VB.Label Label26 
      Caption         =   "Por:"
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
      Left            =   4320
      TabIndex        =   61
      Top             =   4080
      Width           =   495
   End
   Begin VB.Label Label25 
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
      Left            =   495
      TabIndex        =   58
      Top             =   1080
      Width           =   975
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
      Left            =   2400
      TabIndex        =   28
      Top             =   3360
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
      Top             =   3360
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
      Top             =   1680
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
      Left            =   495
      TabIndex        =   22
      Top             =   1680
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
      Left            =   1800
      TabIndex        =   20
      Top             =   1080
      Width           =   855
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
      Left            =   3000
      TabIndex        =   19
      Top             =   1080
      Width           =   735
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
      Left            =   5520
      TabIndex        =   18
      Top             =   1080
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
      Left            =   4080
      TabIndex        =   17
      Top             =   1080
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
      Left            =   10575
      TabIndex        =   12
      Top             =   480
      Width           =   615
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
      Top             =   480
      Width           =   855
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
      Left            =   5415
      TabIndex        =   8
      Top             =   480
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
      Left            =   3615
      TabIndex        =   5
      Top             =   480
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
      Index           =   0
      Left            =   495
      TabIndex        =   4
      Top             =   480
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
      Top             =   120
      Width           =   1215
   End
End
Attribute VB_Name = "frmPedidosVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rstOdsGerada As New ADODB.Recordset
Dim rstPedidoRecusado As New ADODB.Recordset

Private Sub btnAlterarArea_Click()

    If cPlanejamento Then
    
        If Not IsNull(rstPedidos!ods_gerada) Then
            MsgBox "Este pedido já foi convertido em ODS. Não deve ser alterado."
            Exit Sub
        End If
        frmAreaAcionada.Show vbModal, Me
        If strAlteraArea <> "" Then
        If MsgBox("Deseja realmente alterar a Área Acionada de " & rstPedidos!areaacionada & " para " & strAlteraArea, vbYesNo) = vbYes Then
            rstPedidos!areaacionada = strAlteraArea
            rstPedidos.UpdateBatch adAffectCurrent
            MsgBox "Area alterada com exito."
        Else
            Exit Sub
        End If
        End If
    Else
        MsgBox "Voce não tem permissão para alterar este campo."
    End If

End Sub

Private Sub btnCriaODS_Click()
On Error GoTo Err_Sub

    If rstPedidos!liberado.Value = 0 Then
        MsgBox "Este pedido não está liberado p/ ser criada ODS"
        Exit Sub
    End If
    
    If rstPedidos!recusado.Value <> 0 Then
        MsgBox "Este pedido foi recusado pela manutenção."
        Exit Sub
    End If
    
    If IsNull(rstPedidos!ods_gerada.Value) Then
        If VerComando(Me.Name & ".CriarODS", "I", True) Then
            Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
            
            If MsgBox("Você deseja realmente criar uma ODS com base no PEDIDO n° " & rstPedidos!pedido & " ?", vbOKCancel, "Atenção!") = vbCancel Then
                Screen.MousePointer = vbDefault 'vbDefault vbHourglass
                Exit Sub
            End If
            
            'Grava os dados do cabeçalho da ODS
            With rstPedidos
                frmOdsVisual.Adodc1.Recordset.Fields("PEDN") = !pedido
                
'                frmOdsVisual.Adodc1.Recordset.Fields("PIC") = !datapi.Value
'                frmOdsVisual.Adodc1.Recordset.Fields("PFECH").Value = !DATAPT.Value
                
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
        End If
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

Private Sub btnImprimirPedido_Click()

    rsRelat.Open "select * from pedidoslt where pedido=" & rstPedidos!pedido & " and deptosolicitante='" & rstPedidos!DEPTOSOLICITANTE & "'", cnn, adOpenStatic, adLockReadOnly
    
     Set rptPedidoServico.DataSource = rsRelat
     
     rptPedidoServico.Show vbModal, Me
     rsRelat.Close

End Sub


Private Sub btnRecusarPedido_Click()

    If MsgBox("Deseja realmente recusar o pedido nº " & rstPedidos!pedido & " ?", vbYesNo) = vbYes Then
    
        frmRecusaPedido.Show vbModal, Me
    
    End If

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
        Call PedidoRecusado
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
    
    teste = cPlanejamento
          
    btnRecusarPedido.Enabled = (IsNull(rstPedidos!ods_gerada) And teste)
    btnAlterarArea.Enabled = teste
    btnCriaODS.Enabled = teste
    Frame2.Visible = Not IsNull(rstPedidos!ods_gerada)
    Label27.Visible = rstPedidos!liberado
    Label26.Visible = rstPedidos!liberado


End Sub
Private Sub PedidoRecusado()

    If rstPedidos!recusado Then
        With rstPedidoRecusado
            If .State = adStateOpen Then .Close
            .CursorLocation = adUseClient
            .Open "Select * from RecusaPedido WHERE pedidorecusado=" & rstPedidos!pedido, cnn, adOpenStatic, adLockReadOnly
        End With
              
        framePedidoRecusado.Top = 4440
        framePedidoRecusado.Left = 480
        
        Dim objObjeto As Object
    
        For Each objObjeto In Me.Controls
            If objObjeto.Tag = "Rec" Then
                Set objObjeto.DataSource = Nothing
                Set objObjeto.DataSource = rstPedidoRecusado
            End If
        Next
        btnRecusarPedido.Enabled = Not rstPedidos!recusado
   End If
   
        framePedidoRecusado.Visible = rstPedidos!recusado
    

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
    Call PedidoRecusado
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
    Call PedidoRecusado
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
    Call PedidoRecusado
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
    Call PedidoRecusado
    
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

    Call VinculaCampos(rstPedidos, frmPedidosVisual)
    edProcura = rstPedidos!pedido
    Call OdsGerada
    Call PedidoRecusado
    
    txtTratamento.Locked = Not cPlanejamento
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado
    
    rstPedidos.UpdateBatch adAffectCurrent
    If rstOdsGerada.State = adStateOpen Then rstOdsGerada.Close
    If rstPedidoRecusado.State = adStateOpen Then rstPedidoRecusado.Close
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub txtEquipamento_DblClick()
On Error GoTo Errado

    frmDetalheEquipamento.Show vbModal, Me
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
