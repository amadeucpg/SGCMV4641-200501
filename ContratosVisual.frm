VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmContratosVisual 
   Caption         =   "Contratos"
   ClientHeight    =   9135
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12135
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   12146.72
   ScaleMode       =   0  'User
   ScaleWidth      =   20800.74
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnAlterar 
      Height          =   495
      Left            =   4845
      Picture         =   "ContratosVisual.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   177
      ToolTipText     =   "Altera registro"
      Top             =   8520
      Width           =   495
   End
   Begin VB.TextBox Text1 
      DataField       =   "APROPRIAR"
      DataMember      =   "Contratos"
      DataSource      =   "Adodc1"
      Height          =   285
      Left            =   -390
      TabIndex        =   52
      ToolTipText     =   "Apropriar em:"
      Top             =   8640
      Visible         =   0   'False
      Width           =   1290
   End
   Begin VB.CommandButton btnF3Apropriar 
      Caption         =   "..."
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
      Left            =   900
      Style           =   1  'Graphical
      TabIndex        =   51
      ToolTipText     =   "Chama tabela"
      Top             =   8640
      Visible         =   0   'False
      Width           =   375
   End
   Begin MSAdodcLib.Adodc Adodc3 
      Height          =   375
      Left            =   1320
      Top             =   8760
      Visible         =   0   'False
      Width           =   2040
      _ExtentX        =   3598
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
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   5340
      Picture         =   "ContratosVisual.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Cancela"
      Top             =   8520
      Width           =   495
   End
   Begin VB.CommandButton btnOk 
      Height          =   495
      Left            =   4350
      Picture         =   "ContratosVisual.frx":0204
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Sai salvando"
      Top             =   8520
      Width           =   495
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   495
      Left            =   5835
      Picture         =   "ContratosVisual.frx":0306
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Primeiro registro"
      Top             =   8520
      Width           =   495
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   495
      Left            =   6330
      Picture         =   "ContratosVisual.frx":0408
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Volta um registro"
      Top             =   8520
      Width           =   495
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   495
      Left            =   6825
      Picture         =   "ContratosVisual.frx":057A
      Style           =   1  'Graphical
      TabIndex        =   17
      ToolTipText     =   "Avança registro"
      Top             =   8520
      Width           =   495
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   495
      Left            =   7320
      Picture         =   "ContratosVisual.frx":06EC
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Último registro"
      Top             =   8520
      Width           =   495
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   8985
      TabIndex        =   19
      Text            =   "1"
      Top             =   8565
      Width           =   735
   End
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   9705
      Picture         =   "ContratosVisual.frx":07EE
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   8565
      Width           =   375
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
      Left            =   2610
      TabIndex        =   22
      Text            =   "Processo"
      Top             =   0
      Width           =   1695
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   10440
      Top             =   8880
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
      Height          =   8010
      Left            =   120
      TabIndex        =   26
      Top             =   480
      Width           =   11985
      _ExtentX        =   21140
      _ExtentY        =   14129
      _Version        =   393216
      Tabs            =   5
      Tab             =   3
      TabsPerRow      =   5
      TabHeight       =   720
      TabCaption(0)   =   "Cadastro"
      TabPicture(0)   =   "ContratosVisual.frx":0960
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "cboDeptoContratante"
      Tab(0).Control(1)=   "cboAnoOrcamentario"
      Tab(0).Control(2)=   "txtCARTADEAUTORIZAÇÃO"
      Tab(0).Control(3)=   "edMes"
      Tab(0).Control(4)=   "txtSITUAÇÃO"
      Tab(0).Control(5)=   "txtVALOR"
      Tab(0).Control(6)=   "btnF3Situacao"
      Tab(0).Control(7)=   "btnF3ReqData"
      Tab(0).Control(8)=   "btnF3EmpresaContratada"
      Tab(0).Control(9)=   "btnF3IF"
      Tab(0).Control(10)=   "txtEMPRESACONTRATADA"
      Tab(0).Control(11)=   "edDataPedido"
      Tab(0).Control(12)=   "txtPEDIDODATA"
      Tab(0).Control(13)=   "edREQUISIÇÃODATA"
      Tab(0).Control(14)=   "txtREQUISIÇÃO"
      Tab(0).Control(15)=   "btnF3PedidoData"
      Tab(0).Control(16)=   "edIF"
      Tab(0).Control(17)=   "btnF3Gestor"
      Tab(0).Control(18)=   "txtCONTRATOFINANCEIRO"
      Tab(0).Control(19)=   "edModalidade"
      Tab(0).Control(20)=   "Command1"
      Tab(0).Control(21)=   "cboTipo"
      Tab(0).Control(22)=   "btnImprimirAcompanhamento"
      Tab(0).Control(23)=   "cmbSolicitante"
      Tab(0).Control(24)=   "COD_EQUIP"
      Tab(0).Control(25)=   "edUnidade"
      Tab(0).Control(26)=   "edEstrutura"
      Tab(0).Control(27)=   "edDescEquipamento"
      Tab(0).Control(28)=   "edJustificativa"
      Tab(0).Control(29)=   "Text2"
      Tab(0).Control(30)=   "btnF3RespContrato"
      Tab(0).Control(31)=   "edODS"
      Tab(0).Control(32)=   "btnF3ODS"
      Tab(0).Control(33)=   "Text7"
      Tab(0).Control(34)=   "edObjeto"
      Tab(0).Control(35)=   "cmbGestor"
      Tab(0).Control(36)=   "DataCombo1"
      Tab(0).Control(37)=   "lblFieldLabel(44)"
      Tab(0).Control(38)=   "lblFieldLabel(41)"
      Tab(0).Control(39)=   "lblFieldLabel(21)"
      Tab(0).Control(40)=   "lblFieldLabel(15)"
      Tab(0).Control(41)=   "lblFieldLabel(25)"
      Tab(0).Control(42)=   "lblFieldLabel(13)"
      Tab(0).Control(43)=   "lblFieldLabel(12)"
      Tab(0).Control(44)=   "lblFieldLabel(14)"
      Tab(0).Control(45)=   "lblFieldLabel(10)"
      Tab(0).Control(46)=   "lblFieldLabel(4)"
      Tab(0).Control(47)=   "lblFieldLabel(7)"
      Tab(0).Control(48)=   "lblFieldLabel(16)"
      Tab(0).Control(49)=   "lblFieldLabel(19)"
      Tab(0).Control(50)=   "lblFieldLabel(11)"
      Tab(0).Control(51)=   "lblFieldLabel(8)"
      Tab(0).Control(52)=   "lblFieldLabel(22)"
      Tab(0).Control(53)=   "lblFieldLabel(34)"
      Tab(0).Control(54)=   "LabelODS(11)"
      Tab(0).Control(55)=   "LabelODS(10)"
      Tab(0).Control(56)=   "LabelODS(9)"
      Tab(0).Control(57)=   "LabelODS(8)"
      Tab(0).Control(58)=   "edObs"
      Tab(0).Control(59)=   "Label20"
      Tab(0).Control(60)=   "Label2"
      Tab(0).Control(61)=   "lblFieldLabel(2)"
      Tab(0).Control(62)=   "lblFieldLabel(9)"
      Tab(0).Control(63)=   "lblFieldLabel(6)"
      Tab(0).ControlCount=   64
      TabCaption(1)   =   "Acompanhamento do Processo"
      TabPicture(1)   =   "ContratosVisual.frx":097C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame1"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Lançamentos"
      TabPicture(2)   =   "ContratosVisual.frx":0998
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FrameCotacoes"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Anexos"
      TabPicture(3)   =   "ContratosVisual.frx":09B4
      Tab(3).ControlEnabled=   -1  'True
      Tab(3).Control(0)=   "AdodcAnexos"
      Tab(3).Control(0).Enabled=   0   'False
      Tab(3).Control(1)=   "DataGrid1"
      Tab(3).Control(1).Enabled=   0   'False
      Tab(3).Control(2)=   "dialogoAnexarDoc"
      Tab(3).Control(2).Enabled=   0   'False
      Tab(3).Control(3)=   "btnAbrirDoc"
      Tab(3).Control(3).Enabled=   0   'False
      Tab(3).Control(4)=   "btnExcluir"
      Tab(3).Control(4).Enabled=   0   'False
      Tab(3).Control(5)=   "btnAnexar"
      Tab(3).Control(5).Enabled=   0   'False
      Tab(3).Control(6)=   "btnBaixarUm"
      Tab(3).Control(6).Enabled=   0   'False
      Tab(3).Control(7)=   "btnBaixarDocs"
      Tab(3).Control(7).Enabled=   0   'False
      Tab(3).Control(8)=   "Command10"
      Tab(3).Control(8).Enabled=   0   'False
      Tab(3).ControlCount=   9
      TabCaption(4)   =   "Historico"
      TabPicture(4)   =   "ContratosVisual.frx":09D0
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "AdodcHistorico"
      Tab(4).Control(1)=   "DataGrid3"
      Tab(4).Control(2)=   "Label3"
      Tab(4).ControlCount=   3
      Begin VB.CommandButton Command10 
         Caption         =   "Command10"
         Height          =   375
         Left            =   10560
         TabIndex        =   211
         Top             =   6480
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.CommandButton btnBaixarDocs 
         Caption         =   "Baixar Documentos"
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
         Left            =   3615
         TabIndex        =   210
         Top             =   6480
         Width           =   1215
      End
      Begin VB.CommandButton btnBaixarUm 
         Caption         =   "Baixar Documento Selecionado"
         Height          =   615
         Left            =   8880
         TabIndex        =   209
         Top             =   7080
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.ComboBox cboDeptoContratante 
         DataField       =   "Departamento"
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
         DataSource      =   "Adodc1"
         Height          =   315
         ItemData        =   "ContratosVisual.frx":09EC
         Left            =   -65400
         List            =   "ContratosVisual.frx":09F6
         TabIndex        =   197
         Tag             =   "planejamento"
         Top             =   765
         Width           =   1575
      End
      Begin MSAdodcLib.Adodc AdodcHistorico 
         Height          =   375
         Left            =   -70080
         Top             =   7200
         Width           =   2295
         _ExtentX        =   4048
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
         Caption         =   "Histórico"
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
      Begin VB.ComboBox cboAnoOrcamentario 
         DataField       =   "AnoOrcamentario"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   1
         EndProperty
         DataSource      =   "Adodc1"
         Height          =   315
         ItemData        =   "ContratosVisual.frx":0A10
         Left            =   -67800
         List            =   "ContratosVisual.frx":0A53
         TabIndex        =   175
         Tag             =   "planejamento"
         Top             =   790
         Width           =   1575
      End
      Begin VB.TextBox txtCARTADEAUTORIZAÇÃO 
         DataField       =   "CARTA DE AUTORIZAÇÃO"
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -70680
         TabIndex        =   145
         ToolTipText     =   "Carta"
         Top             =   6335
         Width           =   2955
      End
      Begin VB.TextBox edMes 
         DataField       =   "MÊS BASE"
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -64545
         TabIndex        =   141
         ToolTipText     =   "Mês Base"
         Top             =   5540
         Width           =   1095
      End
      Begin VB.TextBox txtSITUAÇÃO 
         DataField       =   "SITUAÇÃO"
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   525
         Left            =   -66720
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   140
         ToolTipText     =   "Situação"
         Top             =   6380
         Width           =   2880
      End
      Begin VB.TextBox txtVALOR 
         DataField       =   "VALOR"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -74370
         TabIndex        =   139
         ToolTipText     =   "Valor"
         Top             =   6335
         Width           =   1905
      End
      Begin VB.CommandButton btnF3Situacao 
         Caption         =   "..."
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
         Left            =   -63840
         Style           =   1  'Graphical
         TabIndex        =   138
         ToolTipText     =   "Chama tabela"
         Top             =   6380
         Width           =   375
      End
      Begin VB.CommandButton btnF3ReqData 
         Caption         =   "..."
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
         Left            =   -70545
         Style           =   1  'Graphical
         TabIndex        =   131
         ToolTipText     =   "Chama tabela"
         Top             =   5525
         Width           =   375
      End
      Begin VB.CommandButton btnF3EmpresaContratada 
         Caption         =   "..."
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
         Left            =   -66705
         Style           =   1  'Graphical
         TabIndex        =   130
         ToolTipText     =   "Chama tabela"
         Top             =   5997
         Width           =   375
      End
      Begin VB.CommandButton btnF3IF 
         Caption         =   "..."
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
         Left            =   -64335
         Style           =   1  'Graphical
         TabIndex        =   129
         ToolTipText     =   "Chama tabela"
         Top             =   5997
         Width           =   375
      End
      Begin VB.TextBox txtEMPRESACONTRATADA 
         DataField       =   "EMPRESA CONTRATADA"
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -73380
         TabIndex        =   128
         ToolTipText     =   "Empresa contratada"
         Top             =   6005
         Width           =   6675
      End
      Begin VB.TextBox edDataPedido 
         DataField       =   "PEDIDO DATA"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd/MM/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -67335
         TabIndex        =   127
         ToolTipText     =   "Data do Pedido"
         Top             =   5540
         Width           =   1140
      End
      Begin VB.TextBox txtPEDIDODATA 
         DataField       =   "PEDIDO"
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -69345
         TabIndex        =   126
         ToolTipText     =   "Pedido"
         Top             =   5540
         Width           =   1545
      End
      Begin VB.TextBox edREQUISIÇÃODATA 
         DataField       =   "REQUISIÇÃO DATA"
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "d/M/yy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   3
         EndProperty
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -71685
         TabIndex        =   125
         ToolTipText     =   "Data da requisição"
         Top             =   5540
         Width           =   1140
      End
      Begin VB.TextBox txtREQUISIÇÃO 
         DataField       =   "REQUISIÇÃO"
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -73935
         TabIndex        =   124
         ToolTipText     =   "Requisição"
         Top             =   5540
         Width           =   1785
      End
      Begin VB.CommandButton btnF3PedidoData 
         Caption         =   "..."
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
         Left            =   -66195
         Style           =   1  'Graphical
         TabIndex        =   123
         ToolTipText     =   "Chama tabela"
         Top             =   5525
         Width           =   375
      End
      Begin VB.TextBox edIF 
         DataField       =   "IF"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -65655
         Locked          =   -1  'True
         TabIndex        =   122
         Top             =   6005
         Width           =   1305
      End
      Begin VB.CommandButton btnF3Gestor 
         Caption         =   "..."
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
         Left            =   -72990
         Style           =   1  'Graphical
         TabIndex        =   115
         Tag             =   "planejamento"
         ToolTipText     =   "Chama tabela"
         Top             =   5187
         Width           =   375
      End
      Begin VB.TextBox txtCONTRATOFINANCEIRO 
         DataField       =   "CONTRATO FINANCEIRO"
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -65580
         TabIndex        =   114
         ToolTipText     =   "Contrato Financeiro"
         Top             =   5195
         Width           =   2175
      End
      Begin VB.ComboBox edModalidade 
         DataField       =   "MODALIDADE"
         DataSource      =   "Adodc1"
         Height          =   315
         ItemData        =   "ContratosVisual.frx":0AD5
         Left            =   -69165
         List            =   "ContratosVisual.frx":0AEE
         Sorted          =   -1  'True
         TabIndex        =   113
         ToolTipText     =   "Modalidade"
         Top             =   5180
         Width           =   2070
      End
      Begin VB.CommandButton Command1 
         Caption         =   "..."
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
         Left            =   -70560
         Style           =   1  'Graphical
         TabIndex        =   112
         Tag             =   "planejamento"
         ToolTipText     =   "Chama tabela"
         Top             =   5187
         Width           =   375
      End
      Begin VB.CommandButton btnAnexar 
         Caption         =   "Anexar Documento"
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
         Left            =   4845
         TabIndex        =   103
         Top             =   6480
         Width           =   1215
      End
      Begin VB.CommandButton btnExcluir 
         Caption         =   "Excluir Documento"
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
         Left            =   7305
         Picture         =   "ContratosVisual.frx":0B95
         TabIndex        =   102
         ToolTipText     =   "Exclui registro"
         Top             =   6480
         Width           =   1215
      End
      Begin VB.CommandButton btnAbrirDoc 
         Caption         =   "Visualizar Documento"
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
         Left            =   6075
         Picture         =   "ContratosVisual.frx":0D07
         TabIndex        =   101
         ToolTipText     =   "Abre documento"
         Top             =   6480
         Width           =   1215
      End
      Begin VB.ComboBox cboTipo 
         DataField       =   "Tipo"
         DataSource      =   "Adodc1"
         Height          =   315
         ItemData        =   "ContratosVisual.frx":15D1
         Left            =   -74880
         List            =   "ContratosVisual.frx":15DB
         TabIndex        =   97
         Tag             =   "planejamento"
         Top             =   775
         Width           =   1575
      End
      Begin VB.CommandButton btnImprimirAcompanhamento 
         Caption         =   "Imprimir Acompanhamento deste contrato"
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
         Left            =   -71160
         TabIndex        =   49
         Top             =   7100
         Width           =   3855
      End
      Begin VB.ComboBox cmbSolicitante 
         DataField       =   "RESP CONTRATAÇÃO"
         DataSource      =   "Adodc1"
         Height          =   315
         ItemData        =   "ContratosVisual.frx":15F5
         Left            =   -71760
         List            =   "ContratosVisual.frx":160E
         TabIndex        =   48
         Tag             =   "planejamento"
         Top             =   790
         Width           =   1575
      End
      Begin VB.TextBox COD_EQUIP 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         DataField       =   "EQUIPAMENTO"
         DataSource      =   "Adodc1"
         Height          =   645
         Left            =   -73125
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   43
         Top             =   1450
         Width           =   4050
      End
      Begin VB.TextBox edUnidade 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         DataField       =   "UNIDADE"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -73875
         Locked          =   -1  'True
         TabIndex        =   42
         Top             =   1450
         Width           =   630
      End
      Begin VB.TextBox edEstrutura 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         DataField       =   "USINA"
         DataSource      =   "Adodc1"
         Height          =   285
         Left            =   -74880
         Locked          =   -1  'True
         TabIndex        =   41
         Top             =   1450
         Width           =   885
      End
      Begin VB.TextBox edDescEquipamento 
         Appearance      =   0  'Flat
         BackColor       =   &H80000000&
         DataField       =   "DESC1"
         DataSource      =   "Adodc1"
         Height          =   645
         Left            =   -68955
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   40
         Top             =   1450
         Width           =   5385
      End
      Begin VB.TextBox edJustificativa 
         DataField       =   "JUSTIFICATIVA"
         DataSource      =   "Adodc1"
         Height          =   735
         Left            =   -74865
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Tag             =   "planejamento"
         ToolTipText     =   "Justificativa"
         Top             =   3320
         Width           =   11340
      End
      Begin VB.TextBox Text2 
         DataField       =   "OBSERVAÇÕES"
         DataSource      =   "Adodc1"
         Height          =   660
         Left            =   -74880
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         ToolTipText     =   "Observações"
         Top             =   4310
         Width           =   11340
      End
      Begin VB.Frame Frame1 
         BorderStyle     =   0  'None
         Height          =   7050
         Left            =   -74880
         TabIndex        =   35
         Top             =   600
         Width           =   11760
         Begin VB.Frame Frame12 
            Caption         =   "Análise e Encaminhamento Interno no Suprimentos"
            Height          =   615
            Left            =   120
            TabIndex        =   199
            Top             =   4200
            Width           =   8535
            Begin VB.TextBox dtLimIntAS 
               DataField       =   "DataLimIntAS"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   205
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton Command13 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   204
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtIntAS 
               DataField       =   "DataIntAS"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               Locked          =   -1  'True
               TabIndex        =   203
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton Command12 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   202
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.CommandButton btnEncaminhamentoIntAS 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":1644
               Style           =   1  'Graphical
               TabIndex        =   201
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnDevolverIntAS 
               Height          =   435
               Left            =   7320
               Picture         =   "ContratosVisual.frx":2046
               Style           =   1  'Graphical
               TabIndex        =   200
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   46
               Left            =   75
               TabIndex        =   207
               Top             =   240
               Width           =   795
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data do Encaminhamento"
               Height          =   195
               Index           =   45
               Left            =   3600
               TabIndex        =   206
               Top             =   240
               Width           =   1845
            End
         End
         Begin VB.Frame Frame11 
            Caption         =   "Emissão da Documentação para Análise da Coordenação"
            Height          =   615
            Left            =   120
            TabIndex        =   178
            Top             =   0
            Width           =   8535
            Begin VB.TextBox dtLimEnvioDoc 
               DataField       =   "DataLimEnvioDoc"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   183
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnCalendarioLimEnvioDoc 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   182
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtEnvioDoc 
               DataField       =   "DataEnvioDoc"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               Locked          =   -1  'True
               TabIndex        =   181
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnCalendarioEnvioDoc 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   180
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.CommandButton btnEmissaoDoc 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":2A48
               Style           =   1  'Graphical
               TabIndex        =   179
               Top             =   120
               Width           =   495
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   43
               Left            =   75
               TabIndex        =   185
               Top             =   300
               Width           =   795
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data do Envio à Coordenação"
               Height          =   195
               Index           =   42
               Left            =   3285
               TabIndex        =   184
               Top             =   300
               Width           =   2160
            End
         End
         Begin VB.TextBox Text6 
            DataField       =   "OBJETO"
            DataSource      =   "Adodc1"
            Height          =   975
            Left            =   8880
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   168
            Tag             =   "planejamento"
            ToolTipText     =   "Objeto do contrato"
            Top             =   4920
            Width           =   2805
         End
         Begin VB.TextBox Text5 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            DataField       =   "DESC1"
            DataSource      =   "Adodc1"
            Height          =   765
            Left            =   8880
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   167
            Top             =   3720
            Width           =   2850
         End
         Begin VB.TextBox Text4 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            DataField       =   "USINA"
            DataSource      =   "Adodc1"
            Height          =   285
            Left            =   8880
            Locked          =   -1  'True
            TabIndex        =   166
            Top             =   2160
            Width           =   885
         End
         Begin VB.TextBox Text3 
            Appearance      =   0  'Flat
            BackColor       =   &H80000000&
            DataField       =   "EQUIPAMENTO"
            DataSource      =   "Adodc1"
            Height          =   645
            Left            =   8880
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   165
            Top             =   2760
            Width           =   2850
         End
         Begin VB.Frame Frame10 
            Caption         =   "Retorno da Diretoria"
            Height          =   615
            Left            =   120
            TabIndex        =   154
            Top             =   3000
            Width           =   8535
            Begin VB.CommandButton btnDevolverDiretoriaCommand10 
               Height          =   435
               Left            =   7320
               Picture         =   "ContratosVisual.frx":344A
               Style           =   1  'Graphical
               TabIndex        =   190
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnRetornoDiretoria 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":3E4C
               Style           =   1  'Graphical
               TabIndex        =   174
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton Command9 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   158
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtRetornoDiretoria 
               DataField       =   "DataRetornoDiretoria"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               Locked          =   -1  'True
               TabIndex        =   157
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton Command8 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   156
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtLimRetornoDiretoria 
               DataField       =   "DataLimRetornoDiretoria"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   155
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data do Retorno da Diretoria"
               Height          =   195
               Index           =   40
               Left            =   3405
               TabIndex        =   160
               Top             =   240
               Width           =   2040
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   39
               Left            =   75
               TabIndex        =   159
               Top             =   240
               Width           =   795
            End
         End
         Begin VB.Frame Frame9 
            Appearance      =   0  'Flat
            Caption         =   "Envio ao Diretoria"
            ForeColor       =   &H80000008&
            Height          =   615
            Left            =   120
            TabIndex        =   147
            Top             =   2400
            Width           =   8535
            Begin VB.CommandButton btnDevolverDir 
               Height          =   435
               Left            =   7320
               Picture         =   "ContratosVisual.frx":484E
               Style           =   1  'Graphical
               TabIndex        =   189
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnEnviarDiretoria 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":5250
               Style           =   1  'Graphical
               TabIndex        =   163
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.TextBox dtLimEnvioDiretoria 
               DataField       =   "DataLimEnvioDiretoria"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   151
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton Command7 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   150
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtEnvioDiretoria 
               DataField       =   "DataEnvioDiretoria"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               Locked          =   -1  'True
               TabIndex        =   149
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton Command6 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   148
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   38
               Left            =   75
               TabIndex        =   153
               Top             =   240
               Width           =   795
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data do Envio a Diretoria"
               Height          =   195
               Index           =   37
               Left            =   3675
               TabIndex        =   152
               Top             =   240
               Width           =   1785
            End
         End
         Begin VB.Frame Frame8 
            Caption         =   "Envio ao Suprimentos"
            Height          =   615
            Left            =   120
            TabIndex        =   105
            Top             =   3600
            Width           =   8535
            Begin VB.CommandButton btnDevolverAS 
               Height          =   435
               Left            =   7320
               Picture         =   "ContratosVisual.frx":5C52
               Style           =   1  'Graphical
               TabIndex        =   191
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnEnviarAS 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":6654
               Style           =   1  'Graphical
               TabIndex        =   164
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton Command5 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   109
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtEnvioAS 
               DataField       =   "DataEnvioAS"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               Locked          =   -1  'True
               TabIndex        =   108
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton Command4 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   107
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtLimEnvioAS 
               DataField       =   "DataLimEnvioAS"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   106
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data do Envio ao Suprimentos"
               Height          =   195
               Index           =   36
               Left            =   3285
               TabIndex        =   111
               Top             =   240
               Width           =   2160
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   35
               Left            =   75
               TabIndex        =   110
               Top             =   240
               Width           =   795
            End
         End
         Begin VB.Frame Frame7 
            Caption         =   "Emissão da Autorização de Inicio"
            Height          =   615
            Left            =   120
            TabIndex        =   89
            Top             =   6000
            Width           =   8535
            Begin VB.CommandButton btnAutorizacaoInicio 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":7056
               Style           =   1  'Graphical
               TabIndex        =   195
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnF3Autorizacao 
               Caption         =   "..."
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
               Left            =   6795
               Style           =   1  'Graphical
               TabIndex        =   95
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox edAUTORIZAÇÃODEINÍCIO 
               DataField       =   "AUTORIZAÇÃO DE INÍCIO"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   285
               Left            =   5520
               TabIndex        =   94
               Tag             =   "planejamento"
               ToolTipText     =   "Autorização de início"
               Top             =   240
               Width           =   1275
            End
            Begin VB.TextBox dtLimAutorizacao 
               DataField       =   "DataLimEmissaoAutorizacao"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   91
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnCalendarioLimEmissaoAutorizacao 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   90
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   33
               Left            =   75
               TabIndex        =   93
               Top             =   240
               Width           =   795
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data da Emissão da Autorização"
               Height          =   195
               Index           =   32
               Left            =   3135
               TabIndex        =   92
               Top             =   240
               Width           =   2310
            End
         End
         Begin VB.Frame Frame6 
            Caption         =   "Conclusão da Licitação"
            Height          =   615
            Left            =   120
            TabIndex        =   82
            Top             =   5400
            Width           =   8535
            Begin VB.CommandButton btnConclusaoLicitacao 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":7A58
               Style           =   1  'Graphical
               TabIndex        =   194
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.TextBox dtLimLicitacao 
               DataField       =   "DataLimConclusaoLicitacao"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   86
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnLimConclusaoLicitacao 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   85
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtLicitacao 
               DataField       =   "DataConclusaoLicitacao"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               TabIndex        =   84
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnbConclusaoLicitacao 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   83
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   31
               Left            =   75
               TabIndex        =   88
               Top             =   240
               Width           =   795
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data da Conclusão da Licitação"
               Height          =   195
               Index           =   30
               Left            =   3165
               TabIndex        =   87
               Top             =   240
               Width           =   2280
            End
         End
         Begin VB.Frame Frame5 
            Caption         =   "Inclusão no GPL"
            Height          =   615
            Left            =   120
            TabIndex        =   75
            Top             =   4800
            Width           =   8535
            Begin VB.CommandButton btnInclusaoGpl 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":845A
               Style           =   1  'Graphical
               TabIndex        =   193
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnDevolverGpl 
               Height          =   435
               Left            =   7320
               Picture         =   "ContratosVisual.frx":8E5C
               Style           =   1  'Graphical
               TabIndex        =   192
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.TextBox dtLimGpl 
               DataField       =   "DataLimInclusaoGpl"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   79
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnLimInclusaoGpl 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   78
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtGpl 
               DataField       =   "DataInclusaoGpl"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               TabIndex        =   77
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnCalendarioInclusaoGpl 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   76
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   29
               Left            =   75
               TabIndex        =   81
               Top             =   240
               Width           =   795
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data da Inclusão no GPL"
               Height          =   195
               Index           =   28
               Left            =   3645
               TabIndex        =   80
               Top             =   240
               Width           =   1800
            End
         End
         Begin VB.Frame Frame4 
            Caption         =   "Retorno com aprovação do PJ"
            Height          =   615
            Left            =   120
            TabIndex        =   68
            Top             =   1800
            Width           =   8535
            Begin VB.CommandButton btnDevolverPJ1 
               Height          =   435
               Left            =   7320
               Picture         =   "ContratosVisual.frx":985E
               Style           =   1  'Graphical
               TabIndex        =   188
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnRetornoPJ 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":A260
               Style           =   1  'Graphical
               TabIndex        =   173
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.TextBox dtLimRetornoPrd 
               DataField       =   "DataLimRetornoPJ"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   72
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnCalendarioLimRetornoPrd 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   71
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtRetornoPrd 
               DataField       =   "DataRetornoPJ"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               Locked          =   -1  'True
               TabIndex        =   70
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnCalendarioRetornoPrd 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   69
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   26
               Left            =   75
               TabIndex        =   74
               Top             =   240
               Width           =   795
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data do Retorno do PJ"
               Height          =   195
               Index           =   18
               Left            =   3810
               TabIndex        =   73
               Top             =   240
               Width           =   1635
            End
         End
         Begin VB.Frame Frame3 
            Caption         =   "Envio da Documentação para Análise do PJ"
            Height          =   615
            Left            =   120
            TabIndex        =   61
            Top             =   1200
            Width           =   8535
            Begin VB.CommandButton btnDevolverPJ 
               Height          =   435
               Left            =   7320
               Picture         =   "ContratosVisual.frx":AC62
               Style           =   1  'Graphical
               TabIndex        =   187
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnEnviarPJ 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":B664
               Style           =   1  'Graphical
               TabIndex        =   162
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.TextBox dtLimPrd 
               DataField       =   "DataLimEnvioPJ"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   65
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnCalendarioLimEnvioPrd 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   64
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtEnvioPrd 
               DataField       =   "DataEnvioPJ"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               Locked          =   -1  'True
               TabIndex        =   63
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnCalendarioEnvioPrd 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   62
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   17
               Left            =   75
               TabIndex        =   67
               Top             =   240
               Width           =   795
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data do Envio ao PJ"
               Height          =   195
               Index           =   5
               Left            =   3975
               TabIndex        =   66
               Top             =   240
               Width           =   1470
            End
         End
         Begin VB.Frame Frame2 
            Caption         =   "Envio da Documentação para Análise da Gerência"
            Height          =   615
            Left            =   120
            TabIndex        =   54
            Top             =   600
            Width           =   8535
            Begin VB.CommandButton btnDevolverDoc 
               Height          =   435
               Left            =   7320
               Picture         =   "ContratosVisual.frx":C066
               Style           =   1  'Graphical
               TabIndex        =   186
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnEnviarDoc 
               Height          =   435
               Left            =   7920
               Picture         =   "ContratosVisual.frx":CA68
               Style           =   1  'Graphical
               TabIndex        =   161
               Tag             =   "gerencia"
               Top             =   120
               Width           =   495
            End
            Begin VB.CommandButton btnCalendarioEmissaoDoc 
               Caption         =   "..."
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
               Left            =   6765
               Style           =   1  'Graphical
               TabIndex        =   59
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtEmissaoDoc 
               DataField       =   "DataEmissaoDoc"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   5520
               Locked          =   -1  'True
               TabIndex        =   58
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.CommandButton btnCalendarioLimDoc 
               Caption         =   "..."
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
               Left            =   2205
               Style           =   1  'Graphical
               TabIndex        =   56
               Tag             =   "planejamento"
               ToolTipText     =   "Chama tabela"
               Top             =   240
               Width           =   375
            End
            Begin VB.TextBox dtLimDoc 
               DataField       =   "DataLimEmissaoDoc"
               BeginProperty DataFormat 
                  Type            =   1
                  Format          =   "dd/MM/yyyy"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   3
               EndProperty
               DataMember      =   "Contratos"
               DataSource      =   "Adodc1"
               Height          =   300
               Left            =   960
               TabIndex        =   55
               Tag             =   "planejamento"
               ToolTipText     =   "Assinatura"
               Top             =   240
               Width           =   1260
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data do Envio à Gerência"
               Height          =   195
               Index           =   3
               Left            =   3600
               TabIndex        =   60
               Top             =   300
               Width           =   1845
            End
            Begin VB.Label lblFieldLabel 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               Caption         =   "Data Limite"
               Height          =   195
               Index           =   1
               Left            =   75
               TabIndex        =   57
               Top             =   300
               Width           =   795
            End
         End
         Begin MSComCtl2.MonthView Calendar1 
            Height          =   2370
            Left            =   10440
            TabIndex        =   50
            Top             =   6240
            Visible         =   0   'False
            Width           =   2490
            _ExtentX        =   4392
            _ExtentY        =   4180
            _Version        =   393216
            ForeColor       =   -2147483630
            BackColor       =   -2147483633
            Appearance      =   1
            StartOfWeek     =   223019009
            CurrentDate     =   40730
         End
         Begin VB.TextBox edASSINATURADOCONTRATO 
            DataField       =   "ASSINATURA DO CONTRATO"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataMember      =   "Contratos"
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   8910
            TabIndex        =   11
            ToolTipText     =   "Assinatura"
            Top             =   225
            Width           =   1260
         End
         Begin VB.TextBox edPREVISÃODECONCLUSÃO 
            DataField       =   "PREVISÃO DE CONCLUSÃO"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataMember      =   "Contratos"
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   8910
            TabIndex        =   9
            Tag             =   "planejamento"
            ToolTipText     =   "Previsão da conclusão"
            Top             =   795
            Width           =   1260
         End
         Begin VB.TextBox edCONCLUSÃO 
            DataField       =   "CONCLUSÃO"
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "dd/MM/yyyy"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   3
            EndProperty
            DataMember      =   "Contratos"
            DataSource      =   "Adodc1"
            Height          =   300
            Left            =   8880
            TabIndex        =   7
            TabStop         =   0   'False
            Tag             =   "planejamento"
            ToolTipText     =   "Conclusão"
            Top             =   1545
            Width           =   1260
         End
         Begin VB.CommandButton btnF3PREVISÃODECONCLUSÃO 
            Caption         =   "..."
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
            Left            =   10140
            Style           =   1  'Graphical
            TabIndex        =   10
            Tag             =   "planejamento"
            ToolTipText     =   "Chama tabela"
            Top             =   795
            Width           =   375
         End
         Begin VB.CommandButton btnF3Assinatura 
            Caption         =   "..."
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
            Left            =   10170
            Style           =   1  'Graphical
            TabIndex        =   12
            ToolTipText     =   "Chama tabela"
            Top             =   240
            Width           =   375
         End
         Begin VB.CommandButton btnF3Conclusao 
            Caption         =   "..."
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
            Left            =   10170
            Style           =   1  'Graphical
            TabIndex        =   8
            Tag             =   "planejamento"
            ToolTipText     =   "Chama tabela"
            Top             =   1545
            Width           =   375
         End
         Begin VB.Label LabelODS 
            Caption         =   "Descrição do Objeto"
            Height          =   255
            Index           =   3
            Left            =   8880
            TabIndex        =   172
            Top             =   4680
            Width           =   1575
         End
         Begin VB.Label LabelODS 
            Caption         =   "Estrutura"
            Height          =   255
            Index           =   2
            Left            =   8880
            TabIndex        =   171
            Top             =   1920
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Equipamento"
            Height          =   255
            Index           =   1
            Left            =   8880
            TabIndex        =   170
            Top             =   2520
            Width           =   975
         End
         Begin VB.Label LabelODS 
            Caption         =   "Descrição da ODS"
            Height          =   255
            Index           =   0
            Left            =   8880
            TabIndex        =   169
            Top             =   3480
            Width           =   1335
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Assinatura do contrato"
            Height          =   195
            Index           =   20
            Left            =   8880
            TabIndex        =   38
            Top             =   0
            Width           =   1590
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Previsão de conclusão"
            Height          =   195
            Index           =   23
            Left            =   8880
            TabIndex        =   37
            Top             =   600
            Width           =   1620
         End
         Begin VB.Label lblFieldLabel 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            Caption         =   "Conclusão"
            Height          =   195
            Index           =   24
            Left            =   8910
            TabIndex        =   36
            Top             =   1245
            Width           =   750
         End
      End
      Begin VB.Frame FrameCotacoes 
         BorderStyle     =   0  'None
         Height          =   7230
         Left            =   -74925
         TabIndex        =   32
         Top             =   475
         Width           =   11520
         Begin VB.CommandButton btnImprimirTa 
            Caption         =   "Imprimir TA"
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
            Left            =   2933
            Style           =   1  'Graphical
            TabIndex        =   100
            ToolTipText     =   "Exclui registro"
            Top             =   6240
            Width           =   1575
         End
         Begin VB.CommandButton Command3 
            Caption         =   "Editar"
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
            Left            =   7613
            TabIndex        =   99
            Top             =   6240
            Width           =   1335
         End
         Begin VB.CommandButton Command2 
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
            Left            =   6053
            TabIndex        =   98
            Top             =   6240
            Width           =   1335
         End
         Begin VB.CommandButton btnExcluirFaturas 
            Caption         =   "Excluir"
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
            Left            =   4733
            Style           =   1  'Graphical
            TabIndex        =   33
            ToolTipText     =   "Exclui registro"
            Top             =   6240
            Width           =   975
         End
         Begin MSDataGridLib.DataGrid DataGrid2 
            Bindings        =   "ContratosVisual.frx":D46A
            Height          =   6000
            Left            =   0
            TabIndex        =   34
            Top             =   0
            Width           =   11460
            _ExtentX        =   20214
            _ExtentY        =   10583
            _Version        =   393216
            AllowUpdate     =   0   'False
            AllowArrows     =   0   'False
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
            ColumnCount     =   16
            BeginProperty Column00 
               DataField       =   "TipoDocumento"
               Caption         =   "Tipo do Documento"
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
               DataField       =   "NUM_FATURA"
               Caption         =   "Numero"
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
               DataField       =   "DATA_FATURA"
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
               DataField       =   "VALOR_FATURA"
               Caption         =   "Valor"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   1
                  Format          =   """R$"" #.##0,00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   2
               EndProperty
            EndProperty
            BeginProperty Column04 
               DataField       =   "OBSERVACOES"
               Caption         =   "Observações"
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
            BeginProperty Column06 
               DataField       =   "TipoDocumento"
               Caption         =   "TipoDocumento"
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
               DataField       =   "Encerramento"
               Caption         =   "Encerramento"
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
               DataField       =   "MedicaoEventos"
               Caption         =   "MedicaoEventos"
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
               DataField       =   "Gerente"
               Caption         =   "Gerente"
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
               DataField       =   "DataRecebimento"
               Caption         =   "DataRecebimento"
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
               DataField       =   "PrazoPagamento"
               Caption         =   "PrazoPagamento"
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
               DataField       =   "Vencimento"
               Caption         =   "Vencimento"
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
               DataField       =   "TipoPagamento"
               Caption         =   "TipoPagamento"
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
               DataField       =   "NumeroPrid"
               Caption         =   "NumeroPrid"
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
               DataField       =   "Recebedor"
               Caption         =   "Recebedor"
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
                  Alignment       =   1
                  Object.Visible         =   -1  'True
                  ColumnWidth     =   959,811
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   1739,906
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
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column07 
                  ColumnWidth     =   1140,095
               EndProperty
               BeginProperty Column08 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column09 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column10 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column11 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column12 
                  ColumnWidth     =   1739,906
               EndProperty
               BeginProperty Column13 
               EndProperty
               BeginProperty Column14 
                  ColumnWidth     =   915,024
               EndProperty
               BeginProperty Column15 
                  ColumnWidth     =   1739,906
               EndProperty
            EndProperty
         End
         Begin MSAdodcLib.Adodc AdodcFaturas 
            Height          =   330
            Left            =   8310
            Top             =   6210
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
      End
      Begin VB.CommandButton btnF3RespContrato 
         Caption         =   "..."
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
         Left            =   -70185
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Chama tabela"
         Top             =   790
         Width           =   375
      End
      Begin VB.TextBox edODS 
         DataField       =   "ODS"
         DataSource      =   "Adodc1"
         Height          =   300
         Left            =   -69525
         TabIndex        =   2
         Tag             =   "planejamento"
         ToolTipText     =   "ODS"
         Top             =   790
         Width           =   900
      End
      Begin VB.CommandButton btnF3ODS 
         Caption         =   "..."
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
         Left            =   -68625
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Chama tabela"
         Top             =   790
         Width           =   375
      End
      Begin VB.TextBox Text7 
         DataField       =   "INÍCIO DO PROCESSO"
         DataMember      =   "Contratos"
         DataSource      =   "Adodc1"
         Enabled         =   0   'False
         Height          =   300
         Left            =   -73200
         TabIndex        =   0
         Tag             =   "planejamento"
         ToolTipText     =   "Início do processo"
         Top             =   790
         Width           =   1290
      End
      Begin VB.TextBox edObjeto 
         DataField       =   "OBJETO"
         DataSource      =   "Adodc1"
         Height          =   735
         Left            =   -74865
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Tag             =   "planejamento"
         ToolTipText     =   "Objeto do contrato"
         Top             =   2330
         Width           =   11325
      End
      Begin MSComDlg.CommonDialog dialogoAnexarDoc 
         Left            =   450
         Top             =   6615
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         CancelError     =   -1  'True
         DialogTitle     =   "Anexar Documento ao Processo"
         Filter          =   "Todos os tipos de arquivos"
         MaxFileSize     =   1000
      End
      Begin MSDataGridLib.DataGrid DataGrid1 
         Bindings        =   "ContratosVisual.frx":D485
         Height          =   5775
         Left            =   120
         TabIndex        =   104
         Top             =   495
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   10186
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
            DataField       =   "RegistroUsuario"
            Caption         =   "Anexado por : Registro"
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
            DataField       =   "NomeArquivo"
            Caption         =   "Nome do Arquivo"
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
            DataField       =   "RegistroUsuario"
            Caption         =   "Anexado por: Registro"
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
            DataField       =   "DataAnexo"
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
               Object.Visible         =   -1  'True
               ColumnWidth     =   1800
            EndProperty
            BeginProperty Column03 
               Object.Visible         =   -1  'True
               ColumnWidth     =   1604,976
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
      Begin MSAdodcLib.Adodc AdodcAnexos 
         Height          =   330
         Left            =   240
         Top             =   7200
         Visible         =   0   'False
         Width           =   2055
         _ExtentX        =   3625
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
         Caption         =   "Anexos"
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
      Begin MSDataListLib.DataCombo cmbGestor 
         Bindings        =   "ContratosVisual.frx":D49F
         DataField       =   "GESTOR"
         DataSource      =   "Adodc1"
         Height          =   315
         Left            =   -74085
         TabIndex        =   116
         Tag             =   "planejamento"
         ToolTipText     =   "Solicitante"
         Top             =   5180
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "SIGLA"
         BoundColumn     =   "SIGLA"
         Text            =   ""
      End
      Begin MSDataListLib.DataCombo DataCombo1 
         Bindings        =   "ContratosVisual.frx":D4B4
         DataField       =   "GestorSuplente"
         DataSource      =   "Adodc1"
         Height          =   315
         Left            =   -71655
         TabIndex        =   117
         Tag             =   "planejamento"
         ToolTipText     =   "Solicitante"
         Top             =   5180
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "SIGLA"
         BoundColumn     =   "SIGLA"
         Text            =   ""
      End
      Begin MSDataGridLib.DataGrid DataGrid3 
         Bindings        =   "ContratosVisual.frx":D4C9
         Height          =   6135
         Left            =   -74880
         TabIndex        =   196
         Top             =   480
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   10821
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
         ColumnCount     =   9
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
            DataField       =   "Formulario"
            Caption         =   "Formulario"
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
            DataField       =   "Operacao"
            Caption         =   "Operacao"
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
            DataField       =   "Numero"
            Caption         =   "Numero"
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
         BeginProperty Column05 
            DataField       =   "Hora"
            Caption         =   "Hora"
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
            DataField       =   "Usuario"
            Caption         =   "Usuario"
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
            DataField       =   "Evento"
            Caption         =   "Evento"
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
            DataField       =   "Detalhe"
            Caption         =   "Detalhe"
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
               ColumnWidth     =   915,024
            EndProperty
            BeginProperty Column01 
               Object.Visible         =   0   'False
               ColumnWidth     =   1739,906
            EndProperty
            BeginProperty Column02 
               Object.Visible         =   0   'False
               ColumnWidth     =   1739,906
            EndProperty
            BeginProperty Column03 
               Object.Visible         =   0   'False
               ColumnWidth     =   915,024
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   794,835
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   2505,26
            EndProperty
            BeginProperty Column07 
               ColumnWidth     =   3195,213
            EndProperty
            BeginProperty Column08 
               ColumnWidth     =   3600
            EndProperty
         EndProperty
      End
      Begin VB.Label Label3 
         Caption         =   "Clique duplo no histórico para visualização individual."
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
         Left            =   -74760
         TabIndex        =   208
         Top             =   6720
         Width           =   4935
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Depto.Contratante"
         Height          =   195
         Index           =   44
         Left            =   -65400
         TabIndex        =   198
         Top             =   480
         Width           =   1305
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Ano Orçamentário"
         Height          =   195
         Index           =   41
         Left            =   -67800
         TabIndex        =   176
         Top             =   500
         Width           =   1275
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Carta de autorização"
         Height          =   195
         Index           =   21
         Left            =   -72240
         TabIndex        =   146
         Top             =   6380
         Width           =   1470
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Valor"
         Height          =   195
         Index           =   15
         Left            =   -74880
         TabIndex        =   144
         Top             =   6380
         Width           =   360
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Situação"
         Height          =   195
         Index           =   25
         Left            =   -67440
         TabIndex        =   143
         Top             =   6380
         Width           =   630
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Mês/Ano base"
         Height          =   195
         Index           =   13
         Left            =   -65655
         TabIndex        =   142
         Top             =   5585
         Width           =   1050
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data"
         Height          =   195
         Index           =   12
         Left            =   -67800
         TabIndex        =   137
         Top             =   5585
         Width           =   345
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Empresa contratada"
         Height          =   195
         Index           =   14
         Left            =   -74880
         TabIndex        =   136
         Top             =   6050
         Width           =   1425
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Pedido"
         Height          =   195
         Index           =   10
         Left            =   -69960
         TabIndex        =   135
         Top             =   5585
         Width           =   495
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Data"
         Height          =   195
         Index           =   4
         Left            =   -72150
         TabIndex        =   134
         Top             =   5585
         Width           =   345
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Requisição"
         Height          =   195
         Index           =   7
         Left            =   -74880
         TabIndex        =   133
         Top             =   5585
         Width           =   795
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "IF"
         Height          =   195
         Index           =   16
         Left            =   -65865
         TabIndex        =   132
         Top             =   6050
         Width           =   135
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Contrato financeiro"
         Height          =   195
         Index           =   19
         Left            =   -66990
         TabIndex        =   121
         Top             =   5240
         Width           =   1335
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Modalidade"
         Height          =   195
         Index           =   11
         Left            =   -70035
         TabIndex        =   120
         Top             =   5240
         Width           =   825
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Gestor 1"
         Height          =   195
         Index           =   8
         Left            =   -74880
         TabIndex        =   119
         Top             =   5240
         Width           =   600
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Gestor 2"
         Height          =   195
         Index           =   22
         Left            =   -72450
         TabIndex        =   118
         Top             =   5240
         Width           =   600
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Tipo do Processo"
         Height          =   195
         Index           =   34
         Left            =   -74880
         TabIndex        =   96
         Top             =   520
         Width           =   1245
      End
      Begin VB.Label LabelODS 
         Caption         =   "Descrição"
         Height          =   255
         Index           =   11
         Left            =   -68880
         TabIndex        =   47
         Top             =   1180
         Width           =   975
      End
      Begin VB.Label LabelODS 
         Caption         =   "Equipamento"
         Height          =   255
         Index           =   10
         Left            =   -73050
         TabIndex        =   46
         Top             =   1180
         Width           =   975
      End
      Begin VB.Label LabelODS 
         Caption         =   "Unidade"
         Height          =   255
         Index           =   9
         Left            =   -73890
         TabIndex        =   45
         Top             =   1180
         Width           =   735
      End
      Begin VB.Label LabelODS 
         Caption         =   "Estrutura"
         Height          =   255
         Index           =   8
         Left            =   -74880
         TabIndex        =   44
         Top             =   1180
         Width           =   975
      End
      Begin VB.Label edObs 
         Caption         =   "Observações"
         Height          =   255
         Left            =   -74865
         TabIndex        =   39
         Top             =   4055
         Width           =   1395
      End
      Begin VB.Label Label20 
         Caption         =   "Descrição"
         Height          =   255
         Left            =   -74865
         TabIndex        =   31
         Top             =   2075
         Width           =   840
      End
      Begin VB.Label Label2 
         Caption         =   "Justificativa"
         Height          =   255
         Left            =   -74865
         TabIndex        =   30
         Top             =   3065
         Width           =   840
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Solicitante"
         Height          =   195
         Index           =   2
         Left            =   -71700
         TabIndex        =   29
         Top             =   535
         Width           =   735
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Nº da ODS"
         Height          =   195
         Index           =   9
         Left            =   -69525
         TabIndex        =   28
         Top             =   550
         Width           =   795
      End
      Begin VB.Label lblFieldLabel 
         AutoSize        =   -1  'True
         Caption         =   "Início do Processo"
         Height          =   195
         Index           =   6
         Left            =   -73200
         TabIndex        =   27
         Top             =   520
         Width           =   1335
      End
   End
   Begin MSAdodcLib.Adodc Adodc10 
      Height          =   330
      Left            =   10200
      Top             =   8535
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
   Begin MSAdodcLib.Adodc AdodcF3 
      Height          =   330
      Left            =   7620
      Top             =   15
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
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Apropriar em"
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   53
      Top             =   7320
      Visible         =   0   'False
      Width           =   885
   End
   Begin VB.Label Label1 
      Caption         =   "Proc."
      Height          =   375
      Left            =   8565
      TabIndex        =   25
      Top             =   8550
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
      TabIndex        =   24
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
      Left            =   120
      TabIndex        =   23
      Top             =   0
      Width           =   2460
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "APROPRIAR:"
      Height          =   255
      Index           =   27
      Left            =   480
      TabIndex        =   21
      Top             =   11655
      Width           =   1815
   End
End
Attribute VB_Name = "frmContratosVisual"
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

Dim CaminhoDestino As String
Private Sub Adodc1_MoveComplete(ByVal adReason As ADODB.EventReasonEnum, _
ByVal pError As ADODB.Error, adStatus As ADODB.EventStatusEnum, ByVal pRecordset As ADODB.Recordset)
On Error GoTo Err_Sub

    If cOperacao <> "Incluir" And Not Adodc1.Recordset.EOF Then
        edProcura.Text = Adodc1.Recordset.Fields("PROCESSO").Value
        
        'Acerto as Faturas
        AdodcFaturas.RecordSource = "Select * from Faturas Where Processo = " & _
        Adodc1.Recordset.Fields("PROCESSO")
        AdodcFaturas.Refresh
        
        'Acerto os anexos relacionados ao processo
        AdodcAnexos.RecordSource = "SELECT * FROM ContratosAnexos WHERE ProcessoAnexo=" & _
        Adodc1.Recordset!PROCESSO & " order by id"
        AdodcAnexos.Refresh
        If AdodcAnexos.Recordset.RecordCount > 0 Then
            btnBaixarDocs.Enabled = True
            btnAbrirDoc.Enabled = True
            btnExcluir.Enabled = True
        Else
            btnBaixarDocs.Enabled = False
            btnAbrirDoc.Enabled = False
            btnExcluir.Enabled = False
        End If
        
        'Acerto os históricos
        AdodcHistorico.RecordSource = "select * from LogEventos where formulario='" & Me.Name & _
        "' and numero=" & Adodc1.Recordset!PROCESSO & " order by data"
        AdodcHistorico.Refresh
    End If
    
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnAbrirDoc_Click()
On Error GoTo Err_Sub

    If Not AdodcAnexos.Recordset.EOF Then
        OpenIt Me, AdodcAnexos.Recordset!caminhonovo
    Else
        MsgBox "Não existe nenhum arquivo para visualização."
    End If
   
Exit_Sub:
    Exit Sub
Err_Sub:
    Select Case Err.Number
        Case 53
            cErro = "Desculpe-me, mas não encontrei o aplicativo "
        Case Else
            cErro = Err.Description
    End Select
    
    MsgBox cErro
    Resume Exit_Sub
End Sub

Private Sub btnAlterar_Click()
On Error GoTo Errado

    cOperacao = "Alterar"
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    
    Unload Me
    
    If IsLoaded("frmContratosListaGerencia") Then
        frmContratosVisual.Adodc1.Recordset.Find "PROCESSO = " & _
        frmContratosListaGerencia.Adodc1.Recordset.Fields("PROCESSO"), , , 1
    Else
        frmContratosVisual.Adodc1.Recordset.Find "PROCESSO = " & _
        frmContratosLista.Adodc1.Recordset.Fields("PROCESSO"), , , 1
    End If
    
    frmContratosVisual.Show vbModal

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnAnexar_Click()
On Error GoTo Errado
Dim ArquivoOriginal As String
Dim ArquivoNovo As String
Dim NomeOrig As String
Dim NovoNome As String
Dim Ext As String
Dim rstDocumento As New ADODB.Recordset
Dim str

    dialogoAnexarDoc.InitDir = "C:\"
    dialogoAnexarDoc.Flags = cdlOFNExplorer
    dialogoAnexarDoc.ShowOpen
    
    If Len(dialogoAnexarDoc.FileName) < 255 Then
        ArquivoOriginal = dialogoAnexarDoc.FileName
    Else
        MsgBox "O nome do arquivo é muito grande. Favor renomear o arquivo" & _
        " com até 255 caracteres e repetir o processo."
        Exit Sub
    End If
    
    Screen.MousePointer = vbHourglass
    
    ArquivoNovo = "\\172.16.4.186\MANUTENCAO\AnexosProcessos\" & Adodc1.Recordset!PROCESSO
    
    If Not ArquivoExiste(ArquivoNovo) Then
        MkDir ArquivoNovo
    End If
    
    NomeOrig = ParseFileName(ArquivoOriginal)
    
    rstDocumento.Open "select * from ContratosAnexos", cnn, adOpenKeyset, adLockOptimistic
    
    With rstDocumento
        .AddNew
        !ProcessoAnexo = Adodc1.Recordset!PROCESSO
        !RegistroUsuario = RegUsusario
        !CaminhoOriginal = ArquivoOriginal
        !DataAnexo = Date
        .Update
        intSeq = !ID
        .Close
        .Open "select * from ContratosAnexos where id=" & intSeq, cnn, adOpenKeyset, adLockOptimistic

        NovoNome = !ProcessoAnexo & "_" & !ID & "_" & NomeOrig
        !NomeArquivo = NovoNome
        !caminhonovo = "\\172.16.4.186\manutencao\AnexosProcessos\" & !ProcessoAnexo & "\" & NovoNome
        ArquivoNovo = !caminhonovo
        .Update
        .Close
    End With
    AdodcAnexos.Refresh
    
On Error GoTo ErroCopia
    
    FileCopy ArquivoOriginal, ArquivoNovo
    

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    If Err.Number = 32755 Then
        MsgBox "Operação cancelada pelo usuário."
    Else
        MsgBox Err.Description
    End If
    
    Resume Exit_SemErro
ErroCopia:
    MsgBox "Erro ao copiar o arquivo para o servidor." & vbCrLf & "Entre em contato com o administrador do sistema."
    
    Resume Exit_SemErro
    
End Sub

Private Sub btnAutorizacaoInicio_Click()
On Error GoTo Errado
Dim rstAnexos As New ADODB.Recordset
    Screen.MousePointer = vbHourglass
    
    strContratosEtapa = "Autoriza Inicio"

    frmContratosEncaminhamento.Show vbModal, Me

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnBaixarDocs_Click()
On Error GoTo Errado

    If AdodcAnexos.Recordset.RecordCount > 0 Then
        frmContratosSalvarDocs.Show vbModal, Me
    Else
        MsgBox "Não existem documentos anexados a este processo."
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnBaixarUm_Click()
On Error GoTo Errado
Dim ArquivoOriginal As String
Dim ArquivoNovo As String
Dim NomeOrig As String
Dim NovoNome As String
Dim Ext As String
Dim str As String

    Screen.MousePointer = vbHourglass
    
    dialogoAnexarDoc.DialogTitle = "Salvar documento selecionado"
    dialogoAnexarDoc.Flags = cdlOFNExplorer
    dialogoAnexarDoc.FileName = AdodcAnexos.Recordset!NomeArquivo
    dialogoAnexarDoc.ShowSave
    
    ArquivoNovo = AdodcAnexos.Recordset!caminhonovo
    str = dialogoAnexarDoc.FileName
    
    Ext = ParsePath(str)
    
On Error GoTo ErroCopia
    
    FileCopy ArquivoNovo, str
    MsgBox "Arquivo salvo com sucesso."

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    If Err.Number = 32755 Then
        MsgBox "Operação cancelada pelo usuário."
    Else
        MsgBox Err.Description
    End If
    
    Resume Exit_SemErro
ErroCopia:
    MsgBox "Erro ao copiar o arquivo do servidor." & vbCrLf & "Entre em contato com o administrador do sistema."
    
    Resume Exit_SemErro

End Sub

Private Sub btnbConclusaoLicitacao_Click()
On Error GoTo Errado

    Set oObjeto = dtLicitacao
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame6.Top - Calendar1.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnCalendarioEmissaoDoc_Click()
On Error GoTo Errado

    Set oObjeto = dtEmissaoDoc

    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame2.Top + Frame2.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCalendarioEnvioDoc_Click()
On Error GoTo Errado

    Set oObjeto = dtEnvioDoc

    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame11.Top + Frame11.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCalendarioEnvioPrd_Click()
On Error GoTo Errado

    Set oObjeto = dtEnvioPrd
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame3.Top + Frame3.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCalendarioInclusaoGpl_Click()
On Error GoTo Errado

    Set oObjeto = dtGpl
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame5.Top - Calendar1.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCalendarioLimDoc_Click()
On Error GoTo Errado

    Set oObjeto = dtLimDoc

    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame2.Top + Frame2.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCalendarioLimEmissaoAutorizacao_Click()
On Error GoTo Errado

    Set oObjeto = dtLimAutorizacao
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame7.Top - Calendar1.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCalendarioLimEnvioDoc_Click()
On Error GoTo Errado

    Set oObjeto = dtLimEnvioDoc

    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame11.Top + Frame11.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCalendarioLimEnvioPrd_Click()
On Error GoTo Errado

    Set oObjeto = dtLimPrd

    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame3.Top + Frame3.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCalendarioLimRetornoPrd_Click()
On Error GoTo Errado

    Set oObjeto = dtLimRetornoPrd
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame4.Top + Frame4.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnCalendarioRetornoPrd_Click()
On Error GoTo Errado

    Set oObjeto = dtRetornoPrd
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame4.Top + Frame4.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnConclusaoLicitacao_Click()
On Error GoTo Errado

    strContratosEtapa = "Concluido GPL"

    frmContratosEncaminhamento.Show vbModal, Me
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnDevolverAS_Click()
On Error GoTo Errado
    
    Screen.MousePointer = vbHourglass
    
    strContratosEtapa = "Devolvido pelo Suprimentos"

    frmContratosEncaminhamento.Show vbModal, Me

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnDevolverDir_Click()
On Error GoTo Errado
    
    Screen.MousePointer = vbHourglass
    
    strContratosEtapa = "Devolvido pela gerencia"

    frmContratosEncaminhamento.Show vbModal, Me

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnDevolverDiretoriaCommand10_Click()
On Error GoTo Errado

    strContratosEtapa = "Devolvido pela diretoria"

    frmContratosEncaminhamento.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnDevolverDoc_Click()
On Error GoTo Errado
    
    Screen.MousePointer = vbHourglass

    strContratosEtapa = "Devolver Gestor"

    frmContratosEncaminhamento.Show vbModal, Me
    

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnDevolverGpl_Click()
On Error GoTo Errado
    
    Screen.MousePointer = vbHourglass
    strContratosEtapa = "Devolver gpl"

    frmContratosEncaminhamento.Show vbModal, Me

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnDevolverIntAS_Click()

    strContratosEtapa = "Devolver Interno AS"

    frmContratosEncaminhamento.Show vbModal, Me

End Sub

Private Sub btnDevolverPJ_Click()
On Error GoTo Errado
    
    Screen.MousePointer = vbHourglass
    strContratosEtapa = "Devolver Coordenador"

    frmContratosEncaminhamento.Show vbModal, Me

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnDevolverPJ1_Click()
On Error GoTo Errado
    
    Screen.MousePointer = vbHourglass
    
    Adodc1.Recordset!DataEnvioPJ = Null
    Adodc1.Recordset.Update
    'Registra o evento
    DataAtual = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
    cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento) values('" & Me.Name & "'," & Adodc1.Recordset!PROCESSO & _
                ",'" & DataAtual & "','" & Time & "'" & _
                ",'" & cNomeUsuario & "', 'Devolvido pelo PJ para correções')"

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnEmissaoDoc_Click()
On Error GoTo Errado
    
    Screen.MousePointer = vbHourglass
    
    If MsgBox("A especificação Técnica e a Qualificação Técnica foram anexadas ao processo?", vbYesNo) = vbYes Then
        strContratosEtapa = "Encaminhar para Coordenador"
    
        frmContratosEncaminhamento.Show vbModal, Me
    
    End If

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnEncaminhamentoIntAS_Click()

    strContratosEtapa = "Encaminhar Interno AS"

    frmContratosEncaminhamento.Show vbModal, Me


End Sub

Private Sub btnEnviarAS_Click()
On Error GoTo Errado

    strContratosEtapa = "Enviar para suprimentos"

    frmContratosEncaminhamento.Show vbModal, Me
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnEnviarDiretoria_Click()
On Error GoTo Errado

    strContratosEtapa = "Enviar para a diretoria"

    frmContratosEncaminhamento.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnEnviarDoc_Click()
On Error GoTo Errado
    Screen.MousePointer = vbHourglass

    strContratosEtapa = "Enviar Gerencia"

    frmContratosEncaminhamento.Show vbModal, Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnEnviarPJ_Click()
On Error GoTo Errado

    strContratosEtapa = "Enviar ao PJ"

    frmContratosEncaminhamento.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub btnexcluir_Click()
On Error GoTo Err_Sub

    Screen.MousePointer = vbHourglass
    If Not AdodcAnexos.Recordset.EOF Then
        If MsgBox("Você deseja realmente excluir este anexo." & vbCrLf & "Esta ação não pode ser revertida.", vbOKCancel, "Atenção!") = vbOK Then
            'Kill (AdodcAnexos.Recordset!caminhonovo)
            AdodcAnexos.Recordset.Delete 1
        End If
    Else
        MsgBox "Não existe arquivo selecionado para excluir."
    End If
    
Exit_Sub:
    Screen.MousePointer = vbDefault
    Exit Sub
Err_Sub:
    MsgBox Err.Description
    Resume Exit_Sub

End Sub

Private Sub btnExcluirFaturas_Click()
On Error GoTo Err_Sub

    If AdodcFaturas.Recordset.RecordCount > 0 Then
        If MsgBox("Você deseja realmente excluir um registro", vbOKCancel, "Atenção!") = vbOK Then
            AdodcFaturas.Recordset.Delete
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
    If Not IsNull(Adodc1.Recordset.Fields("APROPRIAR").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("APROPRIAR").Value
    End If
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

Private Sub btnF3Assinatura_Click()
On Error GoTo Err_Sub
    If edASSINATURADOCONTRATO.Text <> "" Then
        Calendar1.Value = edASSINATURADOCONTRATO.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = edASSINATURADOCONTRATO
    
    Calendar1.Left = edASSINATURADOCONTRATO.Left
    Calendar1.Top = edASSINATURADOCONTRATO.Top + edASSINATURADOCONTRATO.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus
    
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3Autorizacao_Click()
On Error GoTo Errado

    Set oObjeto = edAUTORIZAÇÃODEINÍCIO
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame7.Top - Calendar1.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnF3Conclusao_Click()
On Error GoTo Err_Sub
    edCONCLUSÃO_Click
    
    If lOk Then
        If edCONCLUSÃO.Text <> "" Then
            Calendar1.Value = edCONCLUSÃO.Text
        Else
            Calendar1.Value = Date
        End If
        
        Set oObjeto = edCONCLUSÃO
        
        Calendar1.Left = edCONCLUSÃO.Left
        Calendar1.Top = edCONCLUSÃO.Top + edCONCLUSÃO.Height
        
        Calendar1.Visible = Not Calendar1.Visible
        
        If Calendar1.Visible Then Calendar1.SetFocus
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3EmpresaContratada_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - Fornecedor"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT [RAZÃO SOCIAL] FROM Fornecedor ORDER BY [RAZÃO SOCIAL]"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("EMPRESA CONTRATADA").Value = cRetorno1
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3Gestor_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("GESTOR").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("GESTOR").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT SIGLA, NOME FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY SIGLA"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("GESTOR").Value = cRetorno1
    End If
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
    If Not IsNull(Adodc1.Recordset.Fields("IF").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("IF").Value
    End If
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
        
'        Adodc2.RecordSource = "SELECT USINA,UNIDADE,COD_EQUIP,EQUIPAMENTO FROM ODS WHERE ODS=" & cRetorno1
'        Adodc2.Refresh
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3PedidoData_Click()
On Error GoTo Err_Sub
    If edDataPedido.Text <> "" Then
        Calendar1.Value = edDataPedido.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = edDataPedido
    
    Calendar1.Left = btnF3PedidoData.Left + btnF3PedidoData.Width
    Calendar1.Top = btnF3PedidoData.Top
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3PREVISÃODECONCLUSÃO_Click()
On Error GoTo Err_Sub
    If edPREVISÃODECONCLUSÃO.Text <> "" Then
        Calendar1.Value = edPREVISÃODECONCLUSÃO.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = edPREVISÃODECONCLUSÃO
    
    Calendar1.Left = edPREVISÃODECONCLUSÃO.Left
    Calendar1.Top = edPREVISÃODECONCLUSÃO.Top + edPREVISÃODECONCLUSÃO.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3ReqData_Click()
On Error GoTo Err_Sub

    Calendar1.ZOrder
    If edREQUISIÇÃODATA.Text <> "" Then
        Calendar1.Value = edREQUISIÇÃODATA.Text
    Else
        Calendar1.Value = Date
    End If
    
    Set oObjeto = edREQUISIÇÃODATA
    
    Calendar1.Left = btnF3ReqData.Left + btnF3ReqData.Width
    Calendar1.Top = btnF3ReqData.Top
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3RespContrato_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - SOLICITANTE"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("RESP CONTRATAÇÃO").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("RESP CONTRATAÇÃO").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT SIGLA, NOME FROM AREASCEM ORDER BY SIGLA"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("RESP CONTRATAÇÃO").Value = cRetorno1
        'edNomeResp.Text = cRetorno2
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnF3Situacao_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - Situação"
    frmF3.chkAjustar.Value = 1
    frmF3.Adodc1.RecordSource = "SELECT * FROM SITUAÇÃO"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.Recordset.Fields("SITUAÇÃO").Value = cRetorno1
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnImprimirAcompanhamento_Click()
On Error GoTo Errado

    rsRelat.Open "Select * From Contratos where processo=" & Adodc1.Recordset.Fields("PROCESSO"), cnn, adOpenStatic, adLockReadOnly
    Set rptAcompanhamentoContratos.DataSource = rsRelat
    rptAcompanhamentoContratos.Show vbModal, Me
    rsRelat.Close


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnImprimirTa_Click()
On Error GoTo Errado
   Dim fApp As Excel.Application
   Dim fBook As Excel.Workbook
   Dim fSheet As Excel.Worksheet
   Dim identi
    If AdodcFaturas.Recordset.EOF Then
        MsgBox ("Não existem lançamentos selecionados para impressão.")
        Exit Sub
    Else
        CaminhoDestino = "C:\CEM"
        
        If Not ArquivoExiste(CaminhoDestino) Then
            MkDir CaminhoDestino
        End If
    
    On Error GoTo ErroArquivoOrigem
        identi = Int(Timer)
        Call FileCopy(App.Path & "\ModelosCem\ta0.xlsm", CaminhoDestino & "\ta_" & identi & ".xlsm")
    
        'Carregar o Excel:
        Set fApp = CreateObject("Excel.Application")
        'Crie um WorkBook:
         Set fBook = fApp.Workbooks.Open(CaminhoDestino & "\ta_" & identi & ".xlsm")
        'Defina Uma nova Planilha
        Set fSheet = fApp.ActiveWorkbook.Sheets("Plan2")
        With fSheet
        
        If AdodcFaturas.Recordset("TipoPagamento") = "Reajuste" Then
            .Cells(7, 8) = "(x)"
        Else
            .Cells(6, 8) = "(x)"
        End If
        .Cells(3, 8) = AdodcFaturas.Recordset("NumeroPrid")
        .Cells(12, 7) = AdodcFaturas.Recordset("DataRecebimento")
        .Cells(14, 7) = AdodcFaturas.Recordset("PrazoPagamento")
        .Cells(16, 7) = AdodcFaturas.Recordset("Vencimento")
        .Cells(21, 4) = Adodc1.Recordset("CONTRATO FINANCEIRO")
        .Cells(21, 5) = Adodc1.Recordset("REQUISIÇÃO")
        .Cells(21, 6) = Adodc1.Recordset("ODS")
        .Cells(21, 7) = AdodcFaturas.Recordset("Encerramento")
        .Cells(26, 4) = AdodcFaturas.Recordset("TipoDocumento")
        .Cells(26, 5) = AdodcFaturas.Recordset("NUM_FATURA")
        .Cells(26, 6) = AdodcFaturas.Recordset("VALOR_FATURA")
        .Cells(26, 7) = AdodcFaturas.Recordset("MedicaoEventos")
        .Cells(28, 4) = AdodcFaturas.Recordset("OBSERVACOES")
        .Cells(31, 4) = AdodcFaturas.Recordset("Recebedor")
        .Cells(31, 6) = AdodcFaturas.Recordset("Gerente")
        End With
       
        
        fBook.PrintOut From:=1, To:=1, Copies:=1, Collate:=True, _
            IgnorePrintAreas:=False
            
        fBook.Save
        fApp.Workbooks.Close
        
        MsgBox ("O documento foi enviado para a impressora padrão com sucesso.")
        
        'Limpe as variáveis de Objeto:
        Set fSheet = Nothing
        Set fBook = Nothing
        Set fApp = Nothing
    End If
        
Exit_SemErro:
    Exit Sub
Errado:
        MsgBox Err.Description & " - Erro nº " & Err.Number
        Resume Exit_SemErro
ErroArquivoOrigem:
        MsgBox "Não é possivel executar a tarefa solicitada. Provavelmente a pasta " & vbCrLf & _
               "ModelosCem foi removida ou renomeada idevidamente. Entre em contato" & vbCrLf & _
               "com o administrador do sistema."
        Resume Exit_SemErro

End Sub

Private Sub btnInclusaoGpl_Click()
On Error GoTo Errado

    strContratosEtapa = "Incluir GPL"

    frmContratosEncaminhamento.Show vbModal, Me
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLimConclusaoLicitacao_Click()
On Error GoTo Errado

    Set oObjeto = dtLimLicitacao
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame6.Top - Calendar1.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLimInclusaoGpl_Click()
On Error GoTo Errado

    Set oObjeto = dtLimGpl
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame5.Top - Calendar1.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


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
On Error GoTo Err_Sub
    Dim vCampo As Variant
    
    
    
    If (cOperacao = "Incluir") Or (cOperacao = "Alterar") Then
        
        Dim flagsOk As Boolean
        
        If (edModalidade = "Pagamentos(Agua,Luz,Telefone, etc...)" Or edModalidade = "Diárias de hospedagens") Then
            If (cmbGestor.Text = "" Or edModalidade.Text = "" Or txtEMPRESACONTRATADA.Text = "" Or txtVALOR.Text = "") Then
                        
                MsgBox "Desculpe-me, mas você deve preencher todos os campos obrigatórios, eles ficarão em destaque"
                    
                cmbGestor.BackColor = 8454143
                edModalidade.BackColor = cmbGestor.BackColor
                txtEMPRESACONTRATADA.BackColor = cmbGestor.BackColor
                txtVALOR.BackColor = cmbGestor.BackColor
                
                lOk = False
                cmbGestor.SetFocus
                Exit Sub
            End If
            Adodc1.Recordset![CONCLUSÃO] = Text7.Text
        End If
        
        Adodc1.Recordset.Update
        
        If AdodcFaturas.Recordset.RecordCount > 0 Then
            AdodcFaturas.Recordset.MoveFirst
            While Not AdodcFaturas.Recordset.EOF
                AdodcFaturas.Recordset.Fields("PROCESSO").Value = Adodc1.Recordset.Fields("PROCESSO").Value
                AdodcFaturas.Recordset.MoveNext
            Wend
            AdodcFaturas.Recordset.MoveFirst
            AdodcFaturas.Recordset.Update
        End If
        
        Unload Me
        If IsLoaded("frmContratosLista") Then
            If cOperacao = "Incluir" Then
                Unload frmContratosLista
                frmContratosLista.Show
                frmContratosLista.Adodc1.Recordset.MoveLast
            Else: cOperacao = "Alterar"
                vCampo = frmContratosLista.Adodc1.Recordset.Fields(0).Value
                frmContratosLista.Adodc1.Recordset.Requery
                'Necessário o Find devido o apontador se perder devido ao Requery
                'e assim funciona também qdo a tb está filtrada
                frmContratosLista.Adodc1.Recordset.Find "PROCESSO= " & vCampo
            End If
        ElseIf IsLoaded("frmContratosListaGerencia") Then
            If cOperacao = "Incluir" Then
                Unload frmContratosListaGerencia
                frmContratosListaGerencia.Show
                frmContratosListaGerencia.Adodc1.Recordset.MoveLast
            Else: cOperacao = "Alterar"
                vCampo = frmContratosListaGerencia.Adodc1.Recordset.Fields(0).Value
                frmContratosListaGerencia.Adodc1.Recordset.Requery
                'Necessário o Find devido o apontador se perder devido ao Requery
                'e assim funciona também qdo a tb está filtrada
                frmContratosListaGerencia.Adodc1.Recordset.Find "PROCESSO= " & vCampo
            End If
        End If
    Else
        Unload Me
    End If
On Error GoTo Err_Sub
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

Private Sub btnRetornoDiretoria_Click()
On Error GoTo Errado

    strContratosEtapa = "Enviar da diretoria"

    frmContratosEncaminhamento.Show vbModal, Me
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnRetornoPJ_Click()
On Error GoTo Errado
    
If MsgBox("O parecer judícico foi anexado ao processo?", vbYesNo) = vbYes Then
    Adodc1.Recordset!DataRetornoPJ = Date
    Adodc1.Recordset.Update
    'Registra o evento
    DataAtual = Month(Date) & "/" & Day(Date) & "/" & Year(Date)
    cnn.Execute "insert into LogEventos(Formulario,Numero,Data,Hora,Usuario,Evento) values('" & Me.Name & "'," & Adodc1.Recordset!PROCESSO & _
                    ",'" & DataAtual & "','" & Time & "'" & _
                    ",'" & cNomeUsuario & "', 'Recebimento do Parecer Jurídico.')"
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
        edProcura.Text = Adodc1.Recordset.Fields("PROCESSO").Value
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
        edProcura.Text = Adodc1.Recordset.Fields("PROCESSO").Value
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
    edProcura.Text = Adodc1.Recordset.Fields("PROCESSO").Value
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
            
            If cOperacao = "Incluir" And Not AdodcFaturas.Recordset.EOF Then
                AdodcFaturas.Recordset.MoveFirst
                While Not AdodcFaturas.Recordset.EOF
                    AdodcFaturas.Recordset.Delete
                Wend
            End If
            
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

Private Sub Calendar1_DateClick(ByVal DateClicked As Date)
On Error GoTo Err_Sub

    oObjeto.Text = Calendar1.Value
    If oObjeto.Name = "dtLimAutorizacao" Then
        CalculaDatasContratos
        btnOk.SetFocus
    Else
        oObjeto.SetFocus
    End If
    
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub

End Sub

Private Sub Calendar1_LostFocus()
On Error GoTo Err_Sub

    Calendar1.Visible = False

Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub
Private Sub cboAnoOrcamentario_Validate(Cancel As Boolean)
On Error GoTo Errado

    If cboAnoOrcamentario <> "" Then
        If Val(cboAnoOrcamentario) < 2012 Then
            MsgBox "Este campo deve ser um numero com 4 digitos e maior que 2010"
            cboAnoOrcamentario.BackColor = vbYellow
            cboAnoOrcamentario.SetFocus
        Else
            cboAnoOrcamentario.BackColor = vbWhite
        End If
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub cmbGestor_LostFocus()
On Error GoTo Errado
    Dim i As Integer
    lOk = False
     
    Adodc3.Recordset.MoveFirst
    
    Do While Not Adodc3.Recordset.EOF
        If Adodc3.Recordset.Fields("SIGLA") = cmbGestor.Text Then
            lOk = True
            Exit Do
        End If
        Adodc3.Recordset.MoveNext
    Loop
    
    If Not lOk Then
        cmbGestor.Text = ""
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub


Private Sub Command1_Click()
On Error GoTo Err_Sub
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar.Value = 1
    If Not IsNull(Adodc1.Recordset.Fields("GestorSuplente").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("GestorSuplente").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT SIGLA, NOME FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY SIGLA"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    
    If lOk Then
        Adodc1.Recordset.Fields("GestorSuplente").Value = cRetorno1
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub

End Sub



Private Sub Command10_Click()
    Dim strFileName As String
    
    ' Full path and name of file.
    strFileName = AdodcAnexos.Recordset!caminhonovo
    
    ' Call function to test file lock.
    If FileLocked(strFileName) Then
       ' If the function returns False, open the document.
        Kill strFileName
    End If
End Sub

 Function FileLocked(strFileName As String) As Boolean
      On Error Resume Next

      ' If the file is already opened by another process,
      ' and the specified type of access is not allowed,
      ' the Open operation fails and an error occurs.
      Open strFileName For Binary Access Read Write Lock Read Write As #1
      Close #1

      ' If an error occurs, the document is currently open.
      If Err.Number <> 0 Then
         ' Display the error number and description.
         'MsgBox "Error #" & str(Err.Number) & " - " & Err.Description
         FileLocked = True
         Err.Clear
      End If

End Function

Private Sub Command12_Click()
On Error GoTo Errado

    Set oObjeto = dtIntAS
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame12.Top - Calendar1.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Command13_Click()
On Error GoTo Errado

    Set oObjeto = dtLimIntAS
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame12.Top - Calendar1.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Command2_Click()

    strOperacaContratos = "Incluir"

    frmFaturas.Show vbModal, Me

End Sub

Private Sub Command3_Click()

    strOperacaContratos = "Alterar"

    frmFaturas.Show vbModal, Me

End Sub

Private Sub Command4_Click()
On Error GoTo Errado

    Set oObjeto = dtLimEnvioAS
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame8.Top + Frame8.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub Command5_Click()
On Error GoTo Errado

    Set oObjeto = dtEnvioAS
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame8.Top + Frame8.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Command6_Click()
On Error GoTo Errado

    Set oObjeto = dtEnvioDiretoria
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame9.Top + Frame9.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Command7_Click()
On Error GoTo Errado

    Set oObjeto = dtLimEnvioDiretoria
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame9.Top + Frame9.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Command8_Click()
On Error GoTo Errado

    Set oObjeto = dtLimRetornoDiretoria
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame10.Top + Frame10.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Command9_Click()
On Error GoTo Errado

    Set oObjeto = dtRetornoDiretoria
    
    If oObjeto.Text <> "" Then
        Calendar1.Value = oObjeto.Text
    Else
        Calendar1.Value = Date
    End If
    
    
    Calendar1.Left = oObjeto.Left
    Calendar1.Top = Frame10.Top + Frame10.Height
    
    Calendar1.Visible = Not Calendar1.Visible
    
    If Calendar1.Visible Then Calendar1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub DataGrid1_DblClick()

   btnAbrirDoc_Click

End Sub

Private Sub DataGrid2_DblClick()

    Command3_Click

End Sub

Private Sub DataGrid2_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Err_Sub
    If (AdodcFaturas.Recordset.RecordCount = 0) And (cOperacao <> "Visualizar") Then
        AdodcFaturas.Recordset.AddNew
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub


Sub CalculaDatasContratos()
On Error GoTo Errado

    If dtLimAutorizacao <> "" Then
        If Not IsDate(dtLimAutorizacao) Then
            MsgBox "Favor digitar uma data válida," & vbCrLf & "ou deixar o campo em branco.", vbCritical
            dtLimAutorizacao.SetFocus
            Exit Sub
        Else
            If MsgBox("Deseja que o sistema calcule todas as datas automaticamente?", vbYesNo) = vbNo Then
                Exit Sub
            Else
                Adodc1.Recordset("DataLimConclusaoLicitacao") = DateAdd("d", -15, dtLimAutorizacao)
                Adodc1.Recordset("DataLimInclusaoGpl") = DateAdd("d", -45, dtLimLicitacao)
                Adodc1.Recordset("DataLimEnvioAS") = DateAdd("d", -7, dtLimGpl)
                Adodc1.Recordset("DataLimRetornoDiretoria") = DateAdd("d", -7, dtLimEnvioAS)
                Adodc1.Recordset("DataLimEnvioDiretoria") = DateAdd("d", -7, dtLimRetornoDiretoria)
                Adodc1.Recordset("DataLimRetornoPJ") = DateAdd("d", -3, dtLimEnvioDiretoria)
                Adodc1.Recordset("DataLimEnvioPJ") = DateAdd("d", -10, dtLimRetornoPrd)
                Adodc1.Recordset("DataLimEmissaoDoc") = DateAdd("d", -30, dtLimPrd)
                Adodc1.Recordset("DataLimEnvioDoc") = DateAdd("d", -7, dtLimDoc)
            End If
        End If
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub



Private Sub DataGrid3_DblClick()

    frmContratosHistorico.Show vbModal, Me

End Sub

Private Sub edCONCLUSÃO_Click()
On Error GoTo Err_Sub
    lOk = True
    
If (txtSITUAÇÃO = "CANCELADO" Or txtSITUAÇÃO = "CANCELADO(VIDE JUSTIFICATIVA)") Then

Else
    If (edModalidade = "Contratação por urgência" Or edModalidade = "Nota Fiscal Eletronica") Then
        If cmbGestor.Text = "" Or edModalidade.Text = "" Or txtREQUISIÇÃO.Text = "" Or edREQUISIÇÃODATA.Text = "" Or _
            txtPEDIDODATA.Text = "" Or edDataPedido.Text = "" Or txtEMPRESACONTRATADA.Text = "" Or _
            txtVALOR.Text = "" Or edIF.Text = "" Or edMes.Text = "" Or _
            txtCARTADEAUTORIZAÇÃO.Text = "" Or _
            txtSITUAÇÃO.Text = "" Then
            
            MsgBox "Desculpe-me, mas você deve preencher todos os campos obrigatórios, eles ficarão em destaque"
                
            cmbGestor.BackColor = 8454143
            edModalidade.BackColor = cmbGestor.BackColor
            txtREQUISIÇÃO.BackColor = cmbGestor.BackColor
            edREQUISIÇÃODATA.BackColor = cmbGestor.BackColor
            txtPEDIDODATA.BackColor = cmbGestor.BackColor
            edDataPedido.BackColor = cmbGestor.BackColor
            txtEMPRESACONTRATADA.BackColor = cmbGestor.BackColor
            txtVALOR.BackColor = cmbGestor.BackColor
            edIF.BackColor = cmbGestor.BackColor
            edMes.BackColor = cmbGestor.BackColor
            txtCONTRATOFINANCEIRO.BackColor = vbWhite
            edAUTORIZAÇÃODEINÍCIO.BackColor = vbWhite
            txtCARTADEAUTORIZAÇÃO.BackColor = cmbGestor.BackColor
            edPREVISÃODECONCLUSÃO.BackColor = vbWhite
            txtSITUAÇÃO.BackColor = cmbGestor.BackColor
            edASSINATURADOCONTRATO.BackColor = vbWhite
            
            lOk = False
            cmbGestor.SetFocus
        End If
    ElseIf (edModalidade = "Pagamentos(Agua,Luz,Telefone, etc...)" Or edModalidade = "Diárias de hospedagens") Then
        If (cmbGestor.Text = "" Or edModalidade.Text = "" Or txtEMPRESACONTRATADA.Text = "" Or txtVALOR.Text = "") Then
                    
            MsgBox "Desculpe-me, mas você deve preencher todos os campos obrigatórios, eles ficarão em destaque"
                
            cmbGestor.BackColor = 8454143
            edModalidade.BackColor = cmbGestor.BackColor
            txtEMPRESACONTRATADA.BackColor = cmbGestor.BackColor
            txtVALOR.BackColor = cmbGestor.BackColor
            
            lOk = False
            cmbGestor.SetFocus
        End If
    Else
        If cmbGestor.Text = "" Or edModalidade.Text = "" Or txtREQUISIÇÃO.Text = "" Or edREQUISIÇÃODATA.Text = "" Or _
            txtPEDIDODATA.Text = "" Or edDataPedido.Text = "" Or txtEMPRESACONTRATADA.Text = "" Or _
            txtVALOR.Text = "" Or edIF.Text = "" Or edMes.Text = "" Or _
            txtCONTRATOFINANCEIRO.Text = "" Or edAUTORIZAÇÃODEINÍCIO.Text = "" Or txtCARTADEAUTORIZAÇÃO.Text = "" Or _
            edPREVISÃODECONCLUSÃO.Text = "" Or txtSITUAÇÃO.Text = "" Or edASSINATURADOCONTRATO.Text = "" Then
            
            MsgBox "Desculpe-me, mas você deve preencher todos os campos obrigatórios, eles ficarão em destaque"
                
            cmbGestor.BackColor = 8454143
            edModalidade.BackColor = cmbGestor.BackColor
            txtREQUISIÇÃO.BackColor = cmbGestor.BackColor
            edREQUISIÇÃODATA.BackColor = cmbGestor.BackColor
            txtPEDIDODATA.BackColor = cmbGestor.BackColor
            edDataPedido.BackColor = cmbGestor.BackColor
            txtEMPRESACONTRATADA.BackColor = cmbGestor.BackColor
            txtVALOR.BackColor = cmbGestor.BackColor
            edIF.BackColor = cmbGestor.BackColor
            edMes.BackColor = cmbGestor.BackColor
            txtCONTRATOFINANCEIRO.BackColor = cmbGestor.BackColor
            edAUTORIZAÇÃODEINÍCIO.BackColor = cmbGestor.BackColor
            txtCARTADEAUTORIZAÇÃO.BackColor = cmbGestor.BackColor
            edPREVISÃODECONCLUSÃO.BackColor = cmbGestor.BackColor
            txtSITUAÇÃO.BackColor = cmbGestor.BackColor
            edASSINATURADOCONTRATO.BackColor = cmbGestor.BackColor
            
            lOk = False
            cmbGestor.SetFocus
        End If
    End If
End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub edCONCLUSÃO_GotFocus()
    edCONCLUSÃO_Click
End Sub


Private Sub Form_Activate()
On Error GoTo Errado

    If cOperacao = "Alterar" Then
        btnEmissaoDoc.Enabled = (dtEnvioDoc = "" And cGrupoUsuario <> "SUPRIMENTOS") 'etapa 1
        btnDevolverDoc.Enabled = (dtEnvioDoc <> "" And dtEmissaoDoc = "" And cCoordenador And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 2
        btnEnviarDoc.Enabled = (dtEnvioDoc <> "" And dtEmissaoDoc = "" And cCoordenador And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 2
        btnDevolverPJ.Enabled = (dtEmissaoDoc <> "" And dtEnvioPrd = "" And cGerencia And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 3
        btnEnviarPJ.Enabled = (dtEmissaoDoc <> "" And dtEnvioPrd = "" And cGerencia And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 3
        btnDevolverPJ1.Enabled = (dtEnvioPrd <> "" And dtRetornoPrd = "" And cGerencia And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 4
        btnRetornoPJ.Enabled = (dtEnvioPrd <> "" And dtRetornoPrd = "" And cGerencia And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 4
        btnDevolverDir.Enabled = (dtRetornoPrd <> "" And dtEnvioDiretoria = "" And _
        cGerencia And cGrupoUsuario <> "SUPRIMENTOS") 'etapa 5
        btnEnviarDiretoria.Enabled = (dtRetornoPrd <> "" And dtEnvioDiretoria = "" And _
        cGerencia And cGrupoUsuario <> "SUPRIMENTOS")  'etapa 5
        btnDevolverDiretoriaCommand10.Enabled = (dtEnvioDiretoria <> "" And dtRetornoDiretoria = "" And _
        cDiretor And cGrupoUsuario <> "SUPRIMENTOS") 'etapa 6
        btnRetornoDiretoria.Enabled = (dtEnvioDiretoria <> "" And dtRetornoDiretoria = "" And _
        cDiretor And cGrupoUsuario <> "SUPRIMENTOS") 'etapa 6
        btnDevolverAS.Enabled = (dtRetornoDiretoria <> "" And dtEnvioAS = "" And cGerencia And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 7
        btnEnviarAS.Enabled = (dtRetornoDiretoria <> "" And dtEnvioAS = "" And cGerencia And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 7
        btnDevolverIntAS.Enabled = (dtEnvioAS <> "" And dtIntAS = "" And cGrupoUsuario = "SUPRIMENTOS") 'ETAPA 8
        btnEncaminhamentoIntAS.Enabled = (dtEnvioAS <> "" And dtIntAS = "" And cGrupoUsuario = "SUPRIMENTOS") 'ETAPA 8
        btnDevolverGpl.Enabled = (dtIntAS <> "" And dtGpl = "" And cGrupoUsuario = "SUPRIMENTOS") 'etapa 9
        btnInclusaoGpl.Enabled = (dtIntAS <> "" And dtGpl = "" And cGrupoUsuario = "SUPRIMENTOS") 'etapa 9
        btnConclusaoLicitacao.Enabled = (dtGpl <> "" And dtLicitacao = "" And cCoordenador And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 10
        btnAutorizacaoInicio.Enabled = (dtLicitacao <> "" And edAUTORIZAÇÃODEINÍCIO = "" And _
        cGrupoUsuario <> "SUPRIMENTOS") 'etapa 11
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
Dim objObjeto As Object

    SSTab1.Tab = 0
    ControlaCampos Me
    
    Calendar1.ZOrder
    
    btnImprimirAcompanhamento.Enabled = Not (cOperacao = "Incluir")
    btnImprimirTa.Enabled = Not (cOperacao = "Incluir")
    
    AdodcF3.ConnectionString = cStringConnect
    'Tratados no Adodc1_MoveComplete
    AdodcAnexos.ConnectionString = cStringConnect
    AdodcFaturas.ConnectionString = cStringConnect
    AdodcHistorico.ConnectionString = cStringConnect
    
    'Acerto os solicitantes
    Adodc10.ConnectionString = cStringConnect
    Adodc10.RecordSource = "SELECT SIGLA FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY SIGLA"
    Adodc10.Refresh
    
    Adodc3.ConnectionString = cStringConnect
    Adodc3.RecordSource = "SELECT SIGLA FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY SIGLA"
    Adodc3.Refresh

    Adodc1.ConnectionString = cStringConnect
    
    If IsLoaded("frmContratosLista") Then
        Adodc1.RecordSource = frmContratosLista.Adodc1.RecordSource
    ElseIf IsLoaded("frmContratosListaGerencia") Then
        Adodc1.RecordSource = frmContratosListaGerencia.Adodc1.RecordSource
    Else
        Adodc1.RecordSource = "Select * From Contratos order by PROCESSO"
    End If
    
    Adodc1.Refresh
    
    lblOperacao.Caption = "Operação atual : " & cOperacao
    
    If cOperacao = "Incluir" Then
        Adodc1.Recordset.AddNew
        
        Adodc1.Recordset.Fields("INÍCIO DO PROCESSO") = Date
        Adodc1.Recordset.Fields("GESTOR") = cUsuario
                
        AdodcFaturas.RecordSource = "Select * from Faturas Where Processo = 0"
        AdodcFaturas.Refresh
    End If
        
    Adodc1.Enabled = (cOperacao = "Visualizar")
    btnImprimirTa.Enabled = (cOperacao = "Visualizar")
    btnAlterar.Enabled = (cOperacao = "Visualizar")
    btnOk.Visible = ((cOperacao = "Alterar") Or (cOperacao = "Incluir"))
    
    If cOperacao <> "Visualizar" Then
        For Each objObjeto In Me.Controls
            If objObjeto.Tag = "planejamento" Then
                If TypeOf objObjeto Is TextBox Then
                    objObjeto.Locked = False
                End If
                If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is CommandButton Or TypeOf objObjeto Is ComboBox Then
                    objObjeto.Enabled = cPlanejamento
                End If
            End If
        Next
        For Each objObjeto In Me.Controls
            If objObjeto.Tag = "gerencia" Then If TypeOf objObjeto Is CommandButton Then objObjeto.Enabled = (cGerencia Or (RegUsusario = 1195))
        Next
    End If
    
    btnAbrirDoc.Enabled = True
    btnBaixarUm.Enabled = True
    btnBaixarDocs.Enabled = True
    Text7.Locked = True
    
    If cPerfil = "Manutenção" Then btnAlterar.Enabled = False
    
Exit_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    X = Adodc1.Recordset!PROCESSO
    If IsLoaded("frmContratosLista") Then
        frmContratosLista.Adodc1.Refresh
        frmContratosLista.Adodc1.Recordset.Find "PROCESSO = " & X, , , 1
    ElseIf IsLoaded("frmContratosListaGerencia") Then
        frmContratosListaGerencia.Adodc1.Refresh
        frmContratosListaGerencia.Adodc1.Recordset.Find "PROCESSO = " & X, , , 1
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

