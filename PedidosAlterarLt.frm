VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPedidosAlterarLt 
   Caption         =   "Alteração de pedido"
   ClientHeight    =   6840
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11130
   ControlBox      =   0   'False
   Icon            =   "PedidosAlterarLt.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   6840
   ScaleWidth      =   11130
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
      Left            =   180
      TabIndex        =   57
      Top             =   3960
      Width           =   10815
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
         TabIndex        =   63
         TabStop         =   0   'False
         Top             =   210
         Width           =   1215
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
         TabIndex        =   62
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   210
         Width           =   1455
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
         TabIndex        =   61
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   210
         Width           =   1455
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
         TabIndex        =   59
         TabStop         =   0   'False
         Tag             =   "0"
         Top             =   840
         Width           =   6135
      End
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
         TabIndex        =   58
         TabStop         =   0   'False
         Tag             =   "0"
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
         TabIndex        =   69
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label12 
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
         TabIndex        =   68
         Top             =   240
         Width           =   1455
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
         TabIndex        =   67
         Top             =   240
         Width           =   1335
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
         TabIndex        =   66
         Top             =   600
         Width           =   855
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
         TabIndex        =   65
         Top             =   600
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
         TabIndex        =   64
         Top             =   270
         Width           =   975
      End
   End
   Begin VB.CommandButton btnAprovarEnviar 
      Caption         =   "Aprovar e Enviar para Area de Manutenção"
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
      Left            =   2160
      TabIndex        =   56
      Top             =   6240
      Width           =   2175
   End
   Begin VB.TextBox txtHoraPedido 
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
      Left            =   1680
      Locked          =   -1  'True
      TabIndex        =   54
      TabStop         =   0   'False
      Top             =   720
      Width           =   1095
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
      Left            =   10080
      TabIndex        =   53
      Top             =   6240
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Frame FrameVisto 
      Height          =   495
      Left            =   180
      TabIndex        =   51
      Top             =   5670
      Width           =   10815
      Begin VB.Label lblVisto 
         AutoSize        =   -1  'True
         Caption         =   "Sem aprovação"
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
         Top             =   240
         Width           =   1335
      End
   End
   Begin MSComCtl2.MonthView MonthView1 
      Height          =   2370
      Left            =   3000
      TabIndex        =   0
      Top             =   2040
      Visible         =   0   'False
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   146276353
      CurrentDate     =   39079
   End
   Begin VB.TextBox cmbUnidade 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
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
      Left            =   195
      Locked          =   -1  'True
      TabIndex        =   43
      Top             =   1320
      Width           =   2295
   End
   Begin VB.TextBox txtDataRr 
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
      Height          =   315
      Left            =   8760
      Locked          =   -1  'True
      TabIndex        =   41
      TabStop         =   0   'False
      Top             =   3480
      Width           =   1335
   End
   Begin VB.CommandButton btnDataRr 
      Caption         =   "..."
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
      Left            =   10095
      TabIndex        =   10
      Top             =   3480
      Width           =   510
   End
   Begin VB.CommandButton btnOk 
      Enabled         =   0   'False
      Height          =   495
      Left            =   5025
      Picture         =   "PedidosAlterarLt.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "salver e sair"
      Top             =   6240
      Width           =   495
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   495
      Left            =   6960
      Picture         =   "PedidosAlterarLt.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   40
      Tag             =   "5"
      ToolTipText     =   "Pesquisa código"
      Top             =   6240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   5505
      Picture         =   "PedidosAlterarLt.frx":0B3E
      Style           =   1  'Graphical
      TabIndex        =   12
      Tag             =   "5"
      ToolTipText     =   "Sair"
      Top             =   6240
      Width           =   495
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   495
      Left            =   8940
      Picture         =   "PedidosAlterarLt.frx":0C40
      Style           =   1  'Graphical
      TabIndex        =   39
      Tag             =   "5"
      ToolTipText     =   "Último registro"
      Top             =   6240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   495
      Left            =   8445
      Picture         =   "PedidosAlterarLt.frx":0D42
      Style           =   1  'Graphical
      TabIndex        =   38
      Tag             =   "5"
      ToolTipText     =   "Avança um registro"
      Top             =   6240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   495
      Left            =   7950
      Picture         =   "PedidosAlterarLt.frx":0EB4
      Style           =   1  'Graphical
      TabIndex        =   37
      Tag             =   "5"
      ToolTipText     =   "Volta um registro"
      Top             =   6240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   495
      Left            =   7455
      Picture         =   "PedidosAlterarLt.frx":1026
      Style           =   1  'Graphical
      TabIndex        =   36
      Tag             =   "5"
      ToolTipText     =   "Primeiro registro"
      Top             =   6240
      Visible         =   0   'False
      Width           =   495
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
      Left            =   180
      TabIndex        =   19
      Top             =   3240
      Width           =   8415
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
         Left            =   6600
         Locked          =   -1  'True
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox txtDatapi 
         Alignment       =   2  'Center
         DataField       =   "datapi"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd/MM/yyyy"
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
         Height          =   315
         Left            =   2280
         Locked          =   -1  'True
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton btnDatapi 
         Caption         =   "..."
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
         Left            =   3615
         TabIndex        =   8
         Top             =   240
         Width           =   495
      End
      Begin VB.CommandButton btnDatapt 
         Caption         =   "..."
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
         Left            =   7815
         TabIndex        =   9
         Top             =   240
         Width           =   510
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
         Left            =   4320
         TabIndex        =   22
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
         TabIndex        =   21
         Top             =   270
         Width           =   2175
      End
   End
   Begin VB.CheckBox chkLiberado 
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
      Left            =   7440
      TabIndex        =   7
      Top             =   2760
      Visible         =   0   'False
      Width           =   3375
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
      Left            =   6780
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   1920
      Width           =   4215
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
      Left            =   180
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Tag             =   "1"
      Top             =   1920
      Width           =   6255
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
      Left            =   5340
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   1320
      Width           =   5655
   End
   Begin VB.TextBox txtCodEquip 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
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
      Left            =   2610
      Locked          =   -1  'True
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   1320
      Width           =   2055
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
      Left            =   10020
      Locked          =   -1  'True
      TabIndex        =   16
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
      Left            =   8610
      Locked          =   -1  'True
      TabIndex        =   15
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
      Left            =   180
      Locked          =   -1  'True
      TabIndex        =   1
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
      Height          =   420
      Left            =   1440
      Locked          =   -1  'True
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   105
      Width           =   975
   End
   Begin VB.ComboBox cmbAreaAcionada 
      DataField       =   "AREAACIONADA"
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
      ItemData        =   "PedidosAlterarLt.frx":1128
      Left            =   2835
      List            =   "PedidosAlterarLt.frx":1138
      Sorted          =   -1  'True
      TabIndex        =   2
      Tag             =   "1"
      Top             =   720
      Width           =   1335
   End
   Begin VB.ComboBox cmbInformacao 
      DataField       =   "INFORMACAO"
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
      ItemData        =   "PedidosAlterarLt.frx":1152
      Left            =   4275
      List            =   "PedidosAlterarLt.frx":1154
      Sorted          =   -1  'True
      TabIndex        =   3
      Tag             =   "1"
      Text            =   "cmbInformacao"
      Top             =   720
      Width           =   4215
   End
   Begin VB.CommandButton btnPesqEquip 
      Caption         =   "..."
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
      Left            =   4800
      TabIndex        =   4
      Top             =   1320
      Width           =   495
   End
   Begin VB.ComboBox cmbOrigemServico 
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
      ItemData        =   "PedidosAlterarLt.frx":1156
      Left            =   5010
      List            =   "PedidosAlterarLt.frx":1166
      Sorted          =   -1  'True
      TabIndex        =   46
      Text            =   "cmbOrigem"
      ToolTipText     =   "Classificação"
      Top             =   2880
      Width           =   2145
   End
   Begin VB.ComboBox cmbPrioridade 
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
      ItemData        =   "PedidosAlterarLt.frx":118C
      Left            =   195
      List            =   "PedidosAlterarLt.frx":1196
      Sorted          =   -1  'True
      TabIndex        =   47
      Tag             =   "1"
      Text            =   "cmbPrioridade"
      ToolTipText     =   "Prioridade"
      Top             =   2880
      Width           =   2310
   End
   Begin VB.ComboBox cmbClassificacao 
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
      ItemData        =   "PedidosAlterarLt.frx":11B3
      Left            =   2625
      List            =   "PedidosAlterarLt.frx":11C0
      Sorted          =   -1  'True
      TabIndex        =   48
      Tag             =   "1"
      Text            =   "cmbClassificacao"
      ToolTipText     =   "Classificação"
      Top             =   2880
      Width           =   2265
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
      Left            =   180
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   49
      Top             =   4320
      Width           =   10815
   End
   Begin VB.Label Label15 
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
      Left            =   1815
      TabIndex        =   55
      Top             =   480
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
      Left            =   180
      TabIndex        =   50
      Top             =   4080
      Width           =   1455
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
      Left            =   8760
      TabIndex        =   42
      Top             =   3240
      Width           =   1695
   End
   Begin VB.Label Label13 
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
      Height          =   255
      Left            =   6795
      TabIndex        =   34
      Top             =   1680
      Width           =   2175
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
      Left            =   180
      TabIndex        =   33
      Top             =   1680
      Width           =   1335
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
      Left            =   180
      TabIndex        =   32
      Top             =   1080
      Width           =   975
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
      Left            =   5340
      TabIndex        =   31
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
      Left            =   2610
      TabIndex        =   30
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
      Left            =   10275
      TabIndex        =   29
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
      Left            =   8715
      TabIndex        =   28
      Top             =   480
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
      Left            =   4275
      TabIndex        =   27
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
      Left            =   2835
      TabIndex        =   26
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
      Left            =   195
      TabIndex        =   25
      Top             =   480
      Width           =   1455
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Alteração de pedido"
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
      Left            =   4215
      TabIndex        =   24
      Top             =   0
      Width           =   2850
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
      Left            =   180
      TabIndex        =   23
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label25 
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
      Left            =   2625
      TabIndex        =   44
      Top             =   2640
      Width           =   1455
   End
   Begin VB.Label Label19 
      Caption         =   "Natureza do serviço"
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
      Left            =   5010
      TabIndex        =   45
      Top             =   2640
      Width           =   1935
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
      Left            =   180
      TabIndex        =   35
      Top             =   2640
      Width           =   1455
   End
End
Attribute VB_Name = "frmPedidosAlterarLt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rstCombos As New ADODB.Recordset
Dim rstOdsGerada As New ADODB.Recordset
Dim strData As String
Dim booAlterado As Boolean
Dim booVisto As Boolean
'tag=0 vincula datasource ods gerada
'tag=5 bloqueia e desbloqueia campos quando tem odsgerado ou pedido ja liberado

Private Sub btnAprovarEnviar_Click()
On Error GoTo Errado


    If MsgBox("Deseja realmente aprovar e enviar este pedido para o Planejamento da Manutenção?", vbDefaultButton2 + vbYesNo, "Pergunta") = vbYes Then
        chkVisto = Checked
    
        If chkVisto Then
            rstPedidos!VISTO_POR = cNomeUsuario
            rstPedidos!DATA_VISTO = Date
        Else
            rstPedidos!VISTO_POR = ""
            rstPedidos!DATA_VISTO = Null
        End If
        
        rstPedidos.UpdateBatch adAffectCurrent
        Unload Me
        
    Else
    
        Exit Sub
        
    End If

    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnDataRr_Click()
On Error GoTo Errado

    txtDataRr_DblClick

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

Private Sub btnOk_Click()
On Error GoTo Errado

    If Not Requerido(Me) Then Exit Sub
    
    If Format(txtDatapt, "######") < Format(txtDatapi, "######") Then
        MsgBox "A data de término do serviço não pode ser menor que a data de inicio."
        txtDatapt.BackColor = 8454143
        txtDatapi.BackColor = 8454143
        txtDatapi.SetFocus
        Exit Sub
    Else
        txtDatapt.BackColor = 16777215
        txtDatapi.BackColor = 16777215
    End If


    If MsgBox("Deseja realmente salvar as alterações?", vbDefaultButton2 + vbYesNo, "Pergunta") = vbYes Then
        If booVisto <> rstPedidos!visto Then
            If chkVisto Then
                rstPedidos!VISTO_POR = cNomeUsuario
                rstPedidos!DATA_VISTO = Date
            Else
                rstPedidos!VISTO_POR = ""
                rstPedidos!DATA_VISTO = Null
            End If
        End If
        rstPedidos.UpdateBatch adAffectCurrent
        Unload Me
    Else
        Exit Sub
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnPesqEquip_Click()
On Error GoTo Errado

    frmPesqEquipamentoLt.Show vbModal, Me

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

Private Sub chkLiberado_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo Errado

    Call HabilitaSalvar

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub chkVisto_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo Errado

    Call HabilitaSalvar

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cmbAreaAcionada_DropDown()
On Error GoTo Errado

    Call HabilitaSalvar

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cmbEstrutura_Click()
On Error GoTo Errado

Call HabilitaSalvar

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cmbInformacao_Click()
On Error GoTo Errado
Dim rst As ADODB.Recordset

    Set rst = New ADODB.Recordset
    rst.Open "select nome,telefone,ramal from usuariosexternos where nome ='" & cmbInformacao & "'", cnn, adOpenStatic, adLockReadOnly
    txtTelefone = rst!telefone
    txtRamal = rst!ramal
    rst.Close
    Set rst = Nothing

    Call HabilitaSalvar

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cmbOrigemServico_Click()
On Error GoTo Errado

    Call HabilitaSalvar

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cmbPrioridade_Click()
On Error GoTo Errado

    Call HabilitaSalvar

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub cmbUnidade_Click()
On Error GoTo Errado

    Call HabilitaSalvar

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
    If Not IsNumeric(edProcura) Then
        MsgBox edProcura & " Não é um numero.", vbCritical, "Alerta"
        Exit Sub
    End If
    If IsNull(edProcura) Then
        MsgBox "Desculpe-me, mas você não digitou o número do Pedido p/ eu procurar"
        edProcura.SetFocus
    Else
        cPesq = edProcura.Text
       
        rstPedidos.Find ("Pedido ='" & cPesq & "'"), , , 1
        
        If rstPedidos.EOF Then
            MsgBox "Desculpe-me, mas não pude localizar o Pedido " & edProcura.Text
            rstPedidos.MoveFirst
            Exit Sub
        End If
    'Call VerNivel
        
        Call OdsGerada

    End If
    
Exit_btnLocalizarReg_Click:
    Exit Sub

Err_btnLocalizarReg_Click:
    MsgBox Err.Description
    Resume Exit_btnLocalizarReg_Click

End Sub

Private Sub OdsGerada()
Dim objObjeto As Object

    If Not IsNull(rstPedidos!ods_gerada) Then
        With rstOdsGerada
            If .State = adStateOpen Then .Close
            .CursorLocation = adUseClient
            .Open "Select pedd,[PROGR INÍCIO],PFECH,FECHA,SITUAÇÃO,RELATÓRIO FROM ODS" & _
            " WHERE ODS=" & rstPedidos!ods_gerada, cnn, adOpenStatic, adLockReadOnly
        End With
        
        MsgBox "Este pedido já gerou uma ODS."
        
        For Each objObjeto In Me.Controls
            If objObjeto.Tag <> 5 Then
                If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is ComboBox Then
                    objObjeto.Locked = True
                ElseIf TypeOf objObjeto Is CommandButton Or TypeOf objObjeto Is CheckBox Then
                    objObjeto.Enabled = False
                End If
            End If
        Next
    End If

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
    
    If Not (btnOk.Enabled) Then
        Unload Me
    Else
        If MsgBox("Deseja realmente sair sem salvar as alterações?", vbDefaultButton2 + vbYesNo, "Pergunta") = vbYes Then
            rstPedidos.CancelBatch adAffectCurrent
            Unload Me
        Else
            Exit Sub
        End If
    End If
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
        btnVoltaReg.Enabled = False
    End If
    'Call VerNivel
    
    Call OdsGerada
    
    btnAvancaReg.Enabled = True
    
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
        btnAvancaReg.Enabled = False
    End If
    'Call VerNivel
    
    Call OdsGerada
    
    btnVoltaReg.Enabled = True

 
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstPedidos.MoveLast
    'Call VerNivel
    
        Call OdsGerada

    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True

   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstPedidos.MoveFirst
        'Call VerNivel

    Call OdsGerada

    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo Errado

    Call HabilitaSalvar
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado

    booVisto = False
    chkLiberado.Enabled = (nNivelUsuario >= 5)
    chkVisto.Enabled = (nNivelUsuario >= 5)
    MonthView1.ZOrder 'traz o calendario para a frente
    'preenche combo informação
    With rstCombos
        .Open "select nome from usuariosexternos where grupo='" & cGrupoUsuario & "'", cnn, adOpenStatic, adLockReadOnly
        .MoveFirst
        cmbInformacao.Clear
        Do While Not .EOF
            cmbInformacao.AddItem !NOME
            .MoveNext
        Loop
        .Close
    End With


    Call VinculaCampos(rstPedidos, frmPedidosAlterarLt)
    Call VerNivel
    Call OdsGerada
'    Call PrevisaoMO
'    Call AlocaMO
    
    cmbOrigemServico.Visible = (nNivelUsuario > 3)
    Label19.Visible = (nNivelUsuario > 3)
    
    If chkVisto Then
        lblVisto.Caption = "Aprovado e enviado em " & rstPedidos!DATA_VISTO & " por " & rstPedidos!VISTO_POR
        btnAprovarEnviar.Visible = False
        booVisto = True
    Else
        lblVisto.Caption = "Este pedido ainda não foi aprovado e enviado para a manutenção."
        btnAprovarEnviar.Visible = (nNivelUsuario >= 5)
        booVisto = False
    End If
    
    booAlterado = False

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

Private Sub txtDatapi_DblClick()
On Error GoTo Errado
    
    strData = "Inicio"
    MonthView1.Left = txtDatapi.Left + 420
    MonthView1.Top = txtDataRr.Top + txtDataRr.Height
    MonthView1.Visible = Not MonthView1.Visible
    If txtDatapi <> "" Then
        MonthView1.Value = txtDatapi
    Else
        MonthView1.Value = Date
    End If
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub txtDatapt_DblClick()
On Error GoTo Errado

    strData = "Termino"
    MonthView1.Left = txtDatapt.Left + 420
    MonthView1.Visible = Not MonthView1.Visible
    If txtDatapt <> "" Then
        MonthView1.Value = txtDatapt
    Else
        MonthView1.Value = Date
    End If
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnDatapi_Click()
On Error GoTo Errado

    txtDatapi_DblClick

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnDatapt_Click()
On Error GoTo Errado

    txtDatapt_DblClick

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub MonthView1_DateClick(ByVal DateClicked As Date)
On Error GoTo Errado

    Call HabilitaSalvar
    
    Select Case strData
        Case Is = "Inicio"
            txtDatapi = MonthView1
        Case Is = "Termino"
            txtDatapt = MonthView1
        Case Is = "Relatorio"
            txtDataRr = MonthView1
    End Select

    MonthView1.Visible = False
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub txtDataRr_DblClick()
On Error GoTo Errado

    strData = "Relatorio"
    MonthView1.Left = txtDataRr.Left
    MonthView1.Visible = Not MonthView1.Visible
    If txtDataRr <> "" Then
        MonthView1.Value = txtDataRr
    Else
        MonthView1.Value = Date
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub HabilitaSalvar()
On Error GoTo Errado

    booAlterado = True
    btnOk.Enabled = True

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub VerNivel()
On Error GoTo Errado

Dim objObjeto As Object

    If nNivelUsuario < 5 Then
        If chkVisto.Value = vbChecked Then
            MsgBox "Este pedido já foi aprovado e enviado para manutenção." & vbCrLf & _
                    "Só podera ser alterado pelo pessoal do Planejamento da manutenção."
            For Each objObjeto In Me.Controls
                If objObjeto.Tag <> 5 Then
                    If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is ComboBox Or TypeOf objObjeto Is CheckBox Or TypeOf objObjeto Is CommandButton Then
                        objObjeto.Enabled = False
                    End If
                End If
            Next
            txtDataRr.Enabled = False
            btnDataRr.Enabled = False
        Else
            For Each objObjeto In Me.Controls
                If objObjeto.Tag <> 5 Then
                    If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is ComboBox Or TypeOf objObjeto Is CheckBox Or TypeOf objObjeto Is CommandButton Then
                        objObjeto.Enabled = True
                    End If
                End If
            Next
            txtDataRr.Enabled = True
            btnDataRr.Enabled = True
            chkLiberado.Enabled = (nNivelUsuario > 5)
        End If
    End If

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

Private Sub btnEstrutura_Click()

    frmPesqEstruturalt.Show vbModal, Me

End Sub


