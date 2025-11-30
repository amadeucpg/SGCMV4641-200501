VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPeqComprasVisual 
   Caption         =   "Formulário para encaminhamento de pequenas compras(Nota Fiscal Eletronica)"
   ClientHeight    =   8280
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   10020
   ControlBox      =   0   'False
   Icon            =   "PeqComprasVisual.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8280
   ScaleWidth      =   10020
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnImprimirTa 
      Caption         =   "Imprimir TA"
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
      Left            =   4553
      TabIndex        =   56
      Top             =   7680
      Width           =   1335
   End
   Begin VB.CommandButton btnCadastraFornecedor 
      Caption         =   "Cadastrar Fornecedor"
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
      Left            =   2933
      TabIndex        =   51
      Top             =   7680
      Width           =   1455
   End
   Begin VB.CommandButton btnCadin 
      Caption         =   "Consultar CADIN"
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
      Left            =   1313
      TabIndex        =   50
      Top             =   7680
      Width           =   1455
   End
   Begin VB.CommandButton btnVisualizarImpressao 
      Caption         =   "Imprimir Folha"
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
      Left            =   6053
      TabIndex        =   49
      Top             =   7680
      Width           =   1335
   End
   Begin VB.CommandButton btnOk 
      Height          =   495
      Left            =   7553
      Picture         =   "PeqComprasVisual.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   48
      ToolTipText     =   "Sai salvando"
      Top             =   7680
      Width           =   495
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   8213
      Picture         =   "PeqComprasVisual.frx":09CC
      Style           =   1  'Graphical
      TabIndex        =   47
      ToolTipText     =   "Cancela"
      Top             =   7680
      Width           =   495
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   7455
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   9855
      _ExtentX        =   17383
      _ExtentY        =   13150
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   520
      TabCaption(0)   =   "Dados da Compra"
      TabPicture(0)   =   "PeqComprasVisual.frx":0ACE
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label6"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label5"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label3"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label2"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label16"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label17"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label18"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label19"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label20"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label21"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label22"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "cboGerente"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "cboTipoDocumento"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "dtpData"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "chkExclusividade"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Frame3"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Frame2"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "TXTcODIGOsAP"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "btnPesqEmpresa"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "txtEmpresaContratada"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Frame1"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "cboJustificativa"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "cboComprador"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "cboSigla"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtNumNF"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "txtObservacoes"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "txtValor"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "txtVencimento"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "txtNumPrid"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).ControlCount=   31
      TabCaption(1)   =   "Anexos"
      TabPicture(1)   =   "PeqComprasVisual.frx":0AEA
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "FrameDocumentos"
      Tab(1).ControlCount=   1
      Begin VB.TextBox txtNumPrid 
         Height          =   285
         Left            =   8520
         TabIndex        =   65
         Top             =   2235
         Width           =   1215
      End
      Begin VB.TextBox txtVencimento 
         Height          =   285
         Left            =   8160
         TabIndex        =   63
         Top             =   1155
         Width           =   1575
      End
      Begin VB.TextBox txtValor 
         Alignment       =   1  'Right Justify
         BeginProperty DataFormat 
            Type            =   1
            Format          =   """R$"" #.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
         Height          =   285
         Left            =   8400
         TabIndex        =   61
         Top             =   1755
         Width           =   1335
      End
      Begin VB.TextBox txtObservacoes 
         Height          =   645
         Left            =   240
         TabIndex        =   54
         Top             =   2235
         Width           =   6615
      End
      Begin VB.TextBox txtNumNF 
         Height          =   285
         Left            =   7440
         TabIndex        =   52
         Top             =   1755
         Width           =   855
      End
      Begin VB.Frame FrameDocumentos 
         BorderStyle     =   0  'None
         Height          =   6015
         Left            =   -74880
         TabIndex        =   42
         Top             =   480
         Width           =   9660
         Begin VB.CommandButton btnAnexar 
            Caption         =   "Anexar Documento"
            Height          =   495
            Left            =   3000
            TabIndex        =   45
            Top             =   5400
            Width           =   1095
         End
         Begin VB.CommandButton btnExcluir 
            Caption         =   "Excluir Documento"
            Height          =   495
            Left            =   5280
            Picture         =   "PeqComprasVisual.frx":0B06
            TabIndex        =   44
            ToolTipText     =   "Exclui registro"
            Top             =   5400
            Width           =   1095
         End
         Begin VB.CommandButton btnAbrirDoc 
            Caption         =   "Visualizar Documento"
            Height          =   495
            Left            =   4140
            Picture         =   "PeqComprasVisual.frx":0C78
            TabIndex        =   43
            ToolTipText     =   "Abre documento"
            Top             =   5400
            Width           =   1095
         End
         Begin MSComDlg.CommonDialog dialogoAnexarDoc 
            Left            =   360
            Top             =   5400
            _ExtentX        =   847
            _ExtentY        =   847
            _Version        =   393216
            CancelError     =   -1  'True
            DialogTitle     =   "Anexar Documento à ODS"
            Filter          =   "Todos os tipos de arquivos"
            MaxFileSize     =   1000
         End
         Begin MSDataGridLib.DataGrid DataGrid2 
            Bindings        =   "PeqComprasVisual.frx":1542
            Height          =   5175
            Left            =   30
            TabIndex        =   46
            Top             =   0
            Width           =   9615
            _ExtentX        =   16960
            _ExtentY        =   9128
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
                  ColumnWidth     =   5999,812
               EndProperty
               BeginProperty Column01 
                  ColumnWidth     =   5999,812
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
      End
      Begin VB.ComboBox cboSigla 
         Height          =   315
         ItemData        =   "PeqComprasVisual.frx":1557
         Left            =   240
         List            =   "PeqComprasVisual.frx":1576
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   34
         Top             =   600
         Width           =   1215
      End
      Begin VB.ComboBox cboComprador 
         Height          =   315
         ItemData        =   "PeqComprasVisual.frx":15AF
         Left            =   1560
         List            =   "PeqComprasVisual.frx":15B1
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   33
         Top             =   600
         Width           =   3255
      End
      Begin VB.ComboBox cboJustificativa 
         Height          =   315
         ItemData        =   "PeqComprasVisual.frx":15B3
         Left            =   240
         List            =   "PeqComprasVisual.frx":15C9
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   32
         Top             =   1140
         Width           =   3975
      End
      Begin VB.Frame Frame1 
         Caption         =   "Consultado o Cadin?"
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
         Left            =   4320
         TabIndex        =   29
         Top             =   1020
         Width           =   2055
         Begin VB.OptionButton optCadinSim 
            Caption         =   "Sim"
            Height          =   195
            Left            =   120
            TabIndex        =   31
            Top             =   240
            Width           =   735
         End
         Begin VB.OptionButton optCadinNao 
            Caption         =   "Não"
            Height          =   255
            Left            =   1080
            TabIndex        =   30
            Top             =   210
            Width           =   615
         End
      End
      Begin VB.TextBox txtEmpresaContratada 
         Height          =   285
         Left            =   225
         TabIndex        =   28
         Top             =   1755
         Width           =   3615
      End
      Begin VB.CommandButton btnPesqEmpresa 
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
         Height          =   285
         Left            =   3840
         TabIndex        =   27
         Top             =   1755
         Width           =   375
      End
      Begin VB.TextBox TXTcODIGOsAP 
         Height          =   285
         Left            =   4305
         TabIndex        =   26
         Top             =   1755
         Width           =   1215
      End
      Begin VB.Frame Frame2 
         Caption         =   "Itens"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   240
         TabIndex        =   19
         Top             =   4380
         Width           =   9495
         Begin VB.CommandButton btnAcrescentarItem 
            Caption         =   "Acrescentar Item"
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
            Left            =   120
            TabIndex        =   23
            Top             =   2400
            Width           =   2055
         End
         Begin VB.CommandButton btnEditarItem 
            Caption         =   "Editar item"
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
            Left            =   2280
            TabIndex        =   22
            Top             =   2400
            Width           =   1335
         End
         Begin VB.CommandButton btnExcluirItem 
            Caption         =   "Excluir item"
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
            Left            =   3720
            TabIndex        =   21
            Top             =   2400
            Width           =   1335
         End
         Begin VB.TextBox txtValorTotal 
            Height          =   285
            Left            =   7665
            TabIndex        =   20
            Top             =   2400
            Width           =   1695
         End
         Begin MSDataGridLib.DataGrid DataGrid1 
            Height          =   2055
            Left            =   120
            TabIndex        =   24
            Top             =   240
            Width           =   9255
            _ExtentX        =   16325
            _ExtentY        =   3625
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
            ColumnCount     =   7
            BeginProperty Column00 
               DataField       =   "ID"
               Caption         =   "ID"
               BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
                  Type            =   0
                  Format          =   """R$"" #.##0,00"
                  HaveTrueFalseNull=   0
                  FirstDayOfWeek  =   0
                  FirstWeekOfYear =   0
                  LCID            =   1046
                  SubFormatType   =   0
               EndProperty
            EndProperty
            BeginProperty Column01 
               DataField       =   "ID_PeqCompras"
               Caption         =   "ID_PeqCompras"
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
               DataField       =   "CodigoMaterial"
               Caption         =   "Codigo"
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
               DataField       =   "Descricao"
               Caption         =   "Descricao"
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
               DataField       =   "Unidade"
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
            BeginProperty Column05 
               DataField       =   "Quantidade"
               Caption         =   "Quantidade"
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
               DataField       =   "ValorUnitario"
               Caption         =   "Valor do Item"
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
            SplitCount      =   1
            BeginProperty Split0 
               BeginProperty Column00 
                  Object.Visible         =   0   'False
                  ColumnWidth     =   915,024
               EndProperty
               BeginProperty Column01 
                  Object.Visible         =   0   'False
                  ColumnWidth     =   1230,236
               EndProperty
               BeginProperty Column02 
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column03 
                  ColumnWidth     =   3795,024
               EndProperty
               BeginProperty Column04 
                  Alignment       =   2
                  ColumnWidth     =   1005,165
               EndProperty
               BeginProperty Column05 
                  Alignment       =   2
                  ColumnWidth     =   1200,189
               EndProperty
               BeginProperty Column06 
                  Alignment       =   2
                  ColumnWidth     =   1500,095
               EndProperty
            EndProperty
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Valor Total:"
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
            Left            =   6600
            TabIndex        =   25
            Top             =   2445
            Width           =   1005
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Cotações de Referência"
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
         Left            =   240
         TabIndex        =   2
         Top             =   2940
         Width           =   9495
         Begin VB.TextBox txtEmpresa1 
            Height          =   285
            Left            =   120
            TabIndex        =   10
            Top             =   360
            Width           =   4335
         End
         Begin VB.TextBox txtEmpresa1contato 
            Height          =   285
            Left            =   4640
            TabIndex        =   9
            Top             =   360
            Width           =   1455
         End
         Begin VB.TextBox txtEmpresa1telefone 
            Height          =   285
            Left            =   6280
            TabIndex        =   8
            Top             =   360
            Width           =   1455
         End
         Begin VB.TextBox txtEmpresa1Valor 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   """R$"" #.##0,00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1046
               SubFormatType   =   2
            EndProperty
            Height          =   285
            Left            =   7920
            TabIndex        =   7
            Top             =   360
            Width           =   1455
         End
         Begin VB.TextBox txtEmpresa2 
            Height          =   285
            Left            =   120
            TabIndex        =   6
            Top             =   915
            Width           =   4335
         End
         Begin VB.TextBox txtEmpresa2contato 
            Height          =   285
            Left            =   4635
            TabIndex        =   5
            Top             =   915
            Width           =   1455
         End
         Begin VB.TextBox txtEmpresa2telefone 
            Height          =   285
            Left            =   6285
            TabIndex        =   4
            Top             =   915
            Width           =   1455
         End
         Begin VB.TextBox txtEmpresa2valor 
            Height          =   285
            Left            =   7920
            TabIndex        =   3
            Top             =   915
            Width           =   1455
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Empresa 1:"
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
            TabIndex        =   18
            Top             =   165
            Width           =   960
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "Contato:"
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
            Left            =   4680
            TabIndex        =   17
            Top             =   165
            Width           =   735
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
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
            Height          =   195
            Left            =   6240
            TabIndex        =   16
            Top             =   165
            Width           =   825
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            Caption         =   "Valor Total:"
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
            Left            =   7920
            TabIndex        =   15
            Top             =   165
            Width           =   1005
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "Empresa 2:"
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
            TabIndex        =   14
            Top             =   720
            Width           =   960
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Contato:"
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
            Left            =   4680
            TabIndex        =   13
            Top             =   720
            Width           =   735
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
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
            Height          =   195
            Left            =   6240
            TabIndex        =   12
            Top             =   720
            Width           =   825
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Valor Total:"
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
            Left            =   7920
            TabIndex        =   11
            Top             =   720
            Width           =   1005
         End
      End
      Begin VB.CheckBox chkExclusividade 
         Caption         =   "Exclusividade"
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
         TabIndex        =   1
         Top             =   1260
         Width           =   1575
      End
      Begin MSComCtl2.DTPicker dtpData 
         Height          =   315
         Left            =   8400
         TabIndex        =   35
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   116457473
         CurrentDate     =   40578
      End
      Begin MSDataListLib.DataCombo cboTipoDocumento 
         Bindings        =   "PeqComprasVisual.frx":1665
         Height          =   315
         Left            =   5640
         TabIndex        =   57
         Tag             =   "requerido"
         ToolTipText     =   "Tipo do Documento"
         Top             =   1755
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "TipoDocumento"
         Text            =   ""
         Object.DataMember      =   "cmdTipoDocumento"
      End
      Begin MSDataListLib.DataCombo cboGerente 
         Bindings        =   "PeqComprasVisual.frx":167E
         Height          =   315
         Left            =   5040
         TabIndex        =   59
         Tag             =   "requerido"
         ToolTipText     =   "Gerente"
         Top             =   600
         Width           =   3255
         _ExtentX        =   5741
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "NOME"
         Text            =   ""
         Object.DataMember      =   "cmdGerente"
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         Caption         =   "Numero PRID"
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
         Left            =   7200
         TabIndex        =   66
         Top             =   2280
         Width           =   1170
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         Caption         =   "Vencimento"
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
         Left            =   8175
         TabIndex        =   64
         Top             =   960
         Width           =   1005
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         Caption         =   "Valor Total"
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
         Left            =   8415
         TabIndex        =   62
         Top             =   1560
         Width           =   945
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         Caption         =   "Gerente/Coordenador:"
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
         Left            =   5040
         TabIndex        =   60
         Top             =   360
         Width           =   1920
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         Caption         =   "Tipo do Documento:"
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
         Left            =   5640
         TabIndex        =   58
         Top             =   1560
         Width           =   1740
      End
      Begin VB.Label Label17 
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
         Left            =   240
         TabIndex        =   55
         Top             =   2040
         Width           =   1170
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         Caption         =   "Numero"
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
         Left            =   7455
         TabIndex        =   53
         Top             =   1560
         Width           =   660
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Sigla:"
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
         Left            =   240
         TabIndex        =   41
         Top             =   360
         Width           =   495
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Comprador:"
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
         Left            =   1560
         TabIndex        =   40
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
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
         Height          =   195
         Left            =   8400
         TabIndex        =   39
         Top             =   360
         Width           =   480
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Justificativa:"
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
         Left            =   240
         TabIndex        =   38
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Empresa Contratada:"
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
         Left            =   240
         TabIndex        =   37
         Top             =   1560
         Width           =   1785
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Codigo SAP:"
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
         Left            =   4320
         TabIndex        =   36
         Top             =   1560
         Width           =   1080
      End
   End
End
Attribute VB_Name = "frmPeqComprasVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rstAnexos As New ADODB.Recordset

Private Sub btnAbrirDoc_Click()
On Error GoTo Err_Sub

OpenIt Me, rstAnexos!caminhonovo
   
Exit_Sub:
    Exit Sub

Err_Sub:
    Select Case Err.Number
        Case 53
            cErro = "Desculpe-me, mas não encontrei o aplicativo para abrir este anexo."
        Case Else
            cErro = Err.Description
    End Select
    
    MsgBox cErro
    Resume Exit_Sub
End Sub

Private Sub btnAcrescentarItem_Click()
On Error GoTo Errado

    strOperacaoItens = "Acrescentar"
    frmPeqComprasItem.Show vbModal, Me
    AtualizaValorTotal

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
Dim ArquivoNovo As String
Dim NomeOrig As String
Dim NovoNome As String
Dim Ext As String
Dim rstDocumento As New ADODB.Recordset
Dim str

    dialogoAnexarDoc.InitDir = App.Path
    dialogoAnexarDoc.ShowOpen
    ArquivoOriginal = dialogoAnexarDoc.FileName
    
    With rstDocumento
        .Open "select * from PeqCompras_Anexos order by id", cnn, adOpenKeyset, adLockOptimistic
        .AddNew
        !id_peqcompras = rstPeqCompras!IDPeqCompras
        !CaminhoOriginal = ArquivoOriginal
        .Update
        intSeq = !ID
        .Close
        .Open "select * from PeqCompras_Anexos where id=" & intSeq, cnn, adOpenKeyset, adLockOptimistic
        
        NovoNome = !id_peqcompras & "_" & !ID & "_" & ParseFileName(ArquivoOriginal)
        !NomeNovo = NovoNome
        
        !caminhonovo = App.Path & "\AnexosPeqCompras\" & NovoNome
        FileCopy ArquivoOriginal, !caminhonovo
        .Update
        .Close
    End With
    
    If rstAnexos.State = adStateOpen Then rstAnexos.Close
    rstAnexos.Open "select * from PeqCompras_Anexos where id_PeqCompras=" & rstPeqCompras!IDPeqCompras & " order by ID", cnn, adOpenKeyset, adLockOptimistic
    Set DataGrid2.DataSource = rstAnexos

Exit_SemErro:
    Exit Sub
Errado:

    If Err.Number = 32755 Then
        MsgBox "Operação cancelada pelo usuário."
    Else
        MsgBox Err.Description
    End If
    
    Resume Exit_SemErro
    
End Sub

Private Sub btnCadastraFornecedor_Click()
On Error GoTo Errado

Screen.MousePointer = vbHourglass

    CaminhoDestino = "C:\Documents and Settings\" & sUserID & "\Meus documentos\SGCM"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If

On Error GoTo ErroArquivoOrigem
    Call FileCopy(App.Path & "\ModelosCem\CadastroFornecedor.doc", CaminhoDestino & "\CadastroFornecedor.doc")

On Error GoTo Errado
Dim objWord As New Word.Application
    objWord.Visible = True
    objWord.Documents.Open CaminhoDestino & "\CadastroFornecedor.doc"

Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
        MsgBox Err.Description & " - Erro nº " & Err.Number
        Resume Exit_SemErro
ErroArquivoOrigem:
        MsgBox "Não é possivel executar a tarefa solicitada. Provavelmente a pasta ModelosSGCM" & vbCrLf & _
               "ou um dos seus componentes foi removido ou renomeado idevidamente." & vbCrLf & _
               "Entre em contato com um dos administradores do sistema.", vbCritical, "Erro ao criar o arquivo Excel."
        Resume Exit_SemErro

End Sub

Private Sub btnCadin_Click()
On Error GoTo Errado

    Call ShellExecute(hwnd, "open", "https://www.fazenda.sp.gov.br/cadin_estadual/pages/publ/cadin.aspx", vbNullString, vbNullString, conSwNormal)
 
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnEditarItem_Click()
On Error GoTo Errado

    strOperacaoItens = "Editar"
    frmPeqComprasItem.Show vbModal, Me
    AtualizaValorTotal

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnexcluir_Click()
On Error GoTo Err_Sub
    If MsgBox("Você deseja realmente excluir um registro", vbOKCancel, "Atenção!") = vbOK Then
        Kill (rstAnexos!caminhonovo)
        rstAnexos.Delete 1
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnExcluirItem_Click()
On Error GoTo Errado

    If MsgBox("Deseja realmente excluir o item selecionado?", vbYesNo) = vbYes Then
        rstPeqComprasItens.Delete adAffectCurrent
        rstPeqComprasItens.Requery
        AtualizaValorTotal
    Else
        Exit Sub
    End If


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
            .Cells(3, 8) = rstPeqCompras!NumPrid
            .Cells(8, 8) = "(X)"
            .Cells(12, 7) = rstPeqCompras!DATA
            .Cells(16, 7) = rstPeqCompras!Vencimento
            .Cells(26, 4) = rstPeqCompras!TipoDocumento
            .Cells(26, 5) = rstPeqCompras!NumeroNF
            .Cells(26, 6) = rstPeqCompras!valor
            .Cells(28, 4) = rstPeqCompras!Observacao
            .Cells(31, 4) = rstPeqCompras!COMPRADOR
            .Cells(31, 6) = rstPeqCompras!Gerente
        End With
        
        fBook.PrintOut From:=1, To:=1, Copies:=1, Collate:=True, _
            IgnorePrintAreas:=False
        
    fBook.Save
    fApp.Workbooks.Close
    
        
Exit_SemErro:
    MsgBox ("O documento foi enviado para a impressora padrão com sucesso.")
     
   'Limpe as variáveis de Objeto:
   
    Set fSheet = Nothing
    Set fBook = Nothing
    Set fApp = Nothing
    Exit Sub
Errado:
    MsgBox Err.Description & " - Erro nº " & Err.Number
    Resume Exit_SemErro
ErroArquivoOrigem:
    MsgBox "Não é possivel executar a tarefa solicitada." & vbCrLf & _
           "Entre em contato com o administrador do sistema."
           
    Resume Exit_SemErro

End Sub

Private Sub btnOk_Click()
On Error GoTo Errado
    
    Select Case cOperacao
        Case Is = "Editar"
            If Not VerificaCamposObrigatorios Then Exit Sub
            AlteraRegistro
            Unload Me
        Case Is = "Incluir"
            If Not VerificaCamposObrigatorios Then Exit Sub
            IncluirRegistro
            If MsgBox("Deseja incluir itens nesta compra?", vbYesNo) = vbYes Then
                cOperacao = "Editar"
                Unload Me
                frmPeqComprasVisual.Show vbModal, frmPeqComprasLista
            Else
                Unload Me
            End If
    End Select

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnPesqEmpresa_Click()
On Error GoTo Errado
    
    strTipoLista = "EmpresaContratada"
    frmLista.Show vbModal, Me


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

Private Sub btnVisualizarImpressao_Click()
On Error GoTo Errado

    If optCadinSim Then
        dtenvDados.cmdPeqCompras (rstPeqCompras!IDPeqCompras)
        rptRelPeqCompras.Show vbModal, Me
        dtenvDados.rscmdPeqCompras.Close
    Else
        MsgBox "O CADIN deve ser consultado antes de imprimir o formulário."
    End If
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim rstCombo As New ADODB.Recordset
    'preencher combo comprador
    cboComprador.Clear
    rstCombo.Open "select distinct nome from pessoal where ([FUNÇÃO] like 'gerente%' or [FUNÇÃO] like 'coordenador%' or [FUNÇÃO] like 'técnico%' or [FUNÇÃO] like 'engenheiro%' ) and ([SAÍDA] is null)", cnn, adOpenStatic, adLockReadOnly
    Do While Not rstCombo.EOF
        cboComprador.AddItem rstCombo!NOME
        rstCombo.MoveNext
    Loop
    rstCombo.Close
    
    Me.SSTab1.Tab = 0
    
    Select Case cOperacao
        Case Is = "Visualizar"
            Dim objObjeto As Object
            Me.Caption = Me.Caption & "  -  " & cOperacao
            For Each objObjeto In Me.Controls
                   If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is ComboBox Or _
                    TypeOf objObjeto Is OptionButton Or TypeOf objObjeto Is DTPicker Or _
                        TypeOf objObjeto Is CheckBox Or TypeOf objObjeto Is DataCombo Then
                           objObjeto.Enabled = False
                    End If
              Next
            btnPesqEmpresa.Enabled = False
            btnAcrescentarItem.Enabled = False
            btnOk.Visible = False
            CarregaFormulario
            btnExcluirItem.Enabled = False
            btnEditarItem.Enabled = False
        Case Is = "Editar"
            Me.Caption = Me.Caption & "  -  " & cOperacao
            btnOk.Visible = True
            btnVisualizarImpressao.Visible = False
            btnImprimirTa.Visible = False
            CarregaFormulario
        Case Is = "Incluir"
            Me.Caption = Me.Caption & "  -  " & cOperacao
            dtpData.Value = Now
            Frame2.Visible = False
            btnVisualizarImpressao.Visible = False
            btnImprimirTa.Visible = False
            Me.Height = Me.Height - 3015
            btnOk.Top = btnOk.Top - 3015
            btnSair.Top = btnSair.Top - 3015
    End Select


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Sub CarregaFormulario()
Dim rstTotal As New ADODB.Recordset
  
    If IsLoaded("frmPeqComprasListaCompara") Then
        With rstPeqComprasCompara
            If .State = adStateOpen Then
                dtpData.Value = !DATA
                cboSigla.Text = !SIGLA
                cboComprador.Text = !COMPRADOR
                cboJustificativa = !Motivo
                If !consultacadin Then optCadinSim = True Else optCadinNao = True
                txtEmpresaContratada.Text = !EmpContratadaNome
                TXTcODIGOsAP.Text = !EmpContratadaCodSap
                If Not IsNull(!NumeroNF) Then txtNumNF = !NumeroNF Else txtNumNF = ""
                If Not IsNull(!exclusividade) Then
                    If !exclusividade Then chkExclusividade.Value = 1 Else chkExclusividade.Value = 0
                End If
                If Not IsNull(!EmpresaConsultada1Nome) Then txtEmpresa1 = !EmpresaConsultada1Nome Else txtEmpresa1 = ""
                If Not IsNull(!EmpresaConsultada1Contato) Then txtEmpresa1contato = !EmpresaConsultada1Contato Else txtEmpresa1contato = ""
                If Not IsNull(!EmpresaConsultada1Telefone) Then txtEmpresa1telefone = !EmpresaConsultada1Telefone Else txtEmpresa1telefone = ""
                If Not IsNull(!EmpresaConsultada1Valor) Then txtEmpresa1Valor = Format(!EmpresaConsultada1Valor, "currency") Else txtEmpresa1Valor = ""
                If Not IsNull(!EmpresaConsultada2Nome) Then txtEmpresa2 = !EmpresaConsultada2Nome Else txtEmpresa2 = ""
                If Not IsNull(!EmpresaConsultada2Contato) Then txtEmpresa2contato = !EmpresaConsultada2Contato Else txtEmpresa2contato = ""
                If Not IsNull(!EmpresaConsultada2Telefone) Then txtEmpresa2telefone = !EmpresaConsultada2Telefone Else txtEmpresa2telefone = ""
                If Not IsNull(!EmpresaConsultada2Valor) Then txtEmpresa2valor = Format(!EmpresaConsultada2Valor, "currency") Else txtEmpresa2valor = ""
                If Not IsNull(!Observacao) Then txtObservacoes = !Observacao Else txtObservacoes = ""
                If Not IsNull(!NumPrid) Then txtNumPrid = !NumPrid Else txtNumPrid = ""
                
                rstPeqComprasItens.Open "select * from peqcomprasitens where ID_PeqCompras=" & !IDPeqCompras & " order by ID", cnn, adOpenKeyset, adLockOptimistic
                Set DataGrid1.DataSource = rstPeqComprasItens
                AtualizaValorTotal
            End If
        End With
    Else
            With rstPeqCompras
            If .State = adStateOpen Then
                dtpData.Value = !DATA
                cboSigla.Text = !SIGLA
                cboComprador.Text = !COMPRADOR
                cboJustificativa = !Motivo
                If Not IsNull(!Gerente) Then cboGerente = !Gerente Else cboGerente = ""
                If Not IsNull(!TipoDocumento) Then cboTipoDocumento = !TipoDocumento Else !TipoDocumento = ""
                If Not IsNull(!Vencimento) Then txtVencimento = !Vencimento Else txtVencimento = ""
                If Not IsNull(!valor) Then txtValor = !valor Else txtValor = ""
                If !consultacadin Then optCadinSim = True Else optCadinNao = True
                txtEmpresaContratada.Text = !EmpContratadaNome
                TXTcODIGOsAP.Text = !EmpContratadaCodSap
                If Not IsNull(!NumeroNF) Then txtNumNF = !NumeroNF Else txtNumNF = ""
                If Not IsNull(!exclusividade) Then
                    If !exclusividade Then chkExclusividade.Value = 1 Else chkExclusividade.Value = 0
                End If
                If Not IsNull(!EmpresaConsultada1Nome) Then txtEmpresa1 = !EmpresaConsultada1Nome Else txtEmpresa1 = ""
                If Not IsNull(!EmpresaConsultada1Contato) Then txtEmpresa1contato = !EmpresaConsultada1Contato Else txtEmpresa1contato = ""
                If Not IsNull(!EmpresaConsultada1Telefone) Then txtEmpresa1telefone = !EmpresaConsultada1Telefone Else txtEmpresa1telefone = ""
                If Not IsNull(!EmpresaConsultada1Valor) Then txtEmpresa1Valor = Format(!EmpresaConsultada1Valor, "currency") Else txtEmpresa1Valor = ""
                If Not IsNull(!EmpresaConsultada2Nome) Then txtEmpresa2 = !EmpresaConsultada2Nome Else txtEmpresa2 = ""
                If Not IsNull(!EmpresaConsultada2Contato) Then txtEmpresa2contato = !EmpresaConsultada2Contato Else txtEmpresa2contato = ""
                If Not IsNull(!EmpresaConsultada2Telefone) Then txtEmpresa2telefone = !EmpresaConsultada2Telefone Else txtEmpresa2telefone = ""
                If Not IsNull(!EmpresaConsultada2Valor) Then txtEmpresa2valor = Format(!EmpresaConsultada2Valor, "currency") Else txtEmpresa2valor = ""
                If Not IsNull(!Observacao) Then txtObservacoes = !Observacao Else txtObservacoes = ""
                If Not IsNull(!NumPrid) Then txtNumPrid = !NumPrid Else txtNumPrid = ""
                
                rstPeqComprasItens.Open "select * from peqcomprasitens where ID_PeqCompras=" & !IDPeqCompras & " order by ID", cnn, adOpenKeyset, adLockOptimistic
                Set DataGrid1.DataSource = rstPeqComprasItens
                AtualizaValorTotal
            End If
        End With

    End If
    
End Sub
Sub AtualizaValorTotal()
Dim TOTAL
    
    If rstPeqComprasItens.RecordCount > 0 Then
        rstPeqComprasItens.MoveFirst
        Do While Not rstPeqComprasItens.EOF
        TOTAL = TOTAL + rstPeqComprasItens!ValorUnitario
        rstPeqComprasItens.MoveNext
        Loop
        rstPeqComprasItens.MoveFirst
        txtValorTotal = Format(TOTAL, "currency")
        btnEditarItem.Enabled = True
        btnExcluirItem.Enabled = True
    Else
        txtValorTotal = ""
        btnEditarItem.Enabled = False
        btnExcluirItem.Enabled = False
    End If

End Sub
Function VerificaCamposObrigatorios() As Boolean
Dim Passou As Boolean
    Passou = True
    
    If (cboSigla = "" Or cboSigla = Null) Then
        Passou = False
        cboSigla.BackColor = vbYellow
    Else
        cboSigla.BackColor = vbWhite
    End If
    
    If cboComprador = "" Then
        Passou = False
        cboComprador.BackColor = vbYellow
    Else
        cboComprador.BackColor = vbWhite
    End If
    
    If cboJustificativa = "" Then
        Passou = False
        cboJustificativa.BackColor = vbYellow
    Else
        cboJustificativa.BackColor = vbWhite
    End If
    
    If (txtEmpresaContratada = "" Or txtEmpresaContratada = Null) Then
        Passou = False
        txtEmpresaContratada.BackColor = vbYellow
    Else
        txtEmpresaContratada.BackColor = vbWhite
    End If
        
    If (TXTcODIGOsAP = "" Or TXTcODIGOsAP = Null) Then
        Passou = False
        TXTcODIGOsAP.BackColor = vbYellow
    Else
        TXTcODIGOsAP.BackColor = vbWhite
    End If
    
    If (Not optCadinSim And Not optCadinNao) Then
        Passou = False
        Frame1.BackColor = vbYellow
    Else
        Frame1.BackColor = vbButtonFace
    End If
    
    If chkExclusividade.Value = 0 Then
        If txtEmpresa1 = "" Then
            Passou = False
            txtEmpresa1.BackColor = vbYellow
        Else
            txtEmpresa1.BackColor = vbWhite
        End If
        
        If txtEmpresa2 = "" Then
            Passou = False
            txtEmpresa2.BackColor = vbYellow
        Else
            txtEmpresa2.BackColor = vbWhite
        End If
    Else
        txtEmpresa1.BackColor = vbWhite
        txtEmpresa2.BackColor = vbWhite
    End If

    If Not Passou Then MsgBox "Existem campos obrigatórios que estão sem preenchimento."
    
    If chkExclusividade.Value = 1 Then
        If txtEmpresa1 <> "" Or txtEmpresa2 <> "" Then
            Passou = False
            MsgBox "Se este fornecedor é exclusivo, não é possivel cotar outros fornecedores."
            txtEmpresa1.BackColor = vbYellow
            txtEmpresa2.BackColor = vbYellow
            chkExclusividade.BackColor = vbYellow
        Else
            txtEmpresa1.BackColor = vbWhite
            txtEmpresa2.BackColor = vbWhite
            chkExclusividade.BackColor = vbButtonFace
        End If
    End If
    
    VerificaCamposObrigatorios = Passou

End Function
Sub AlteraRegistro()
    With rstPeqCompras
        !DATA = dtpData.Value
        !SIGLA = cboSigla.Text
        !COMPRADOR = cboComprador.Text
        !Motivo = cboJustificativa
        !Gerente = cboGerente
        !TipoDocumento = cboTipoDocumento
        !Vencimento = txtVencimento
        !valor = txtValor
        If optCadinSim Then !consultacadin = True
        If optCadinNao Then !consultacadin = False
        !exclusividade = chkExclusividade.Value
        !EmpContratadaNome = txtEmpresaContratada.Text
        !EmpContratadaCodSap = TXTcODIGOsAP.Text
        If IsNumeric(txtNumNF) Then !NumeroNF = txtNumNF
        !EmpresaConsultada1Nome = txtEmpresa1
        !EmpresaConsultada1Contato = txtEmpresa1contato
        !EmpresaConsultada1Telefone = txtEmpresa1telefone
        If IsNumeric(txtEmpresa1Valor) Then !EmpresaConsultada1Valor = txtEmpresa1Valor
        !EmpresaConsultada2Nome = txtEmpresa2
        !EmpresaConsultada2Contato = txtEmpresa2contato
        !EmpresaConsultada2Telefone = txtEmpresa2telefone
        If IsNumeric(txtEmpresa2valor) Then !EmpresaConsultada2Valor = txtEmpresa2valor
        !Observacao = txtObservacoes
        !NumPrid = txtNumPrid
        .Update
        MsgBox "Alteração realizada com sucesso."
    End With
End Sub
Sub IncluirRegistro()
Dim rst As New ADODB.Recordset
Dim Numero As Integer

    rst.Open "select max(IDPeqCompras) from peqcompras", cnn, adOpenStatic, adLockReadOnly
    Numero = rst(0)
    rst.Close
    
    With rstPeqCompras
        .AddNew
        !IDPeqCompras = Numero + 1
        !DATA = dtpData.Value
        !SIGLA = cboSigla.Text
        !COMPRADOR = cboComprador.Text
        !Motivo = cboJustificativa
        !Gerente = cboGerente
        !TipoDocumento = cboTipoDocumento
        !Vencimento = txtVencimento
        !valor = txtValor
        If optCadinSim Then !consultacadin = True
        If optCadinNao Then !consultacadin = False
        !exclusividade = chkExclusividade.Value
        !EmpContratadaNome = txtEmpresaContratada.Text
        !EmpContratadaCodSap = TXTcODIGOsAP.Text
        If IsNumeric(txtNumNF) Then !NumeroNF = txtNumNF
        !EmpresaConsultada1Nome = txtEmpresa1
        !EmpresaConsultada1Contato = txtEmpresa1contato
        !EmpresaConsultada1Telefone = txtEmpresa1telefone
        If IsNumeric(txtEmpresa1Valor) Then !EmpresaConsultada1Valor = txtEmpresa1Valor
        !EmpresaConsultada2Nome = txtEmpresa2
        !EmpresaConsultada2Contato = txtEmpresa2contato
        !EmpresaConsultada2Telefone = txtEmpresa2telefone
        If IsNumeric(txtEmpresa2valor) Then !EmpresaConsultada2Valor = txtEmpresa2valor
        !Observacao = txtObservacoes
        !NumPrid = txtNumPrid
        .Update
        .Requery
        .MoveLast
        frmPeqComprasLista.txtContar = rstPeqCompras.RecordCount
        MsgBox "Inclusão realizada com sucesso."
    End With
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    If rstPeqComprasItens.State = adStateOpen Then rstPeqComprasItens.Close
    If rstAnexos.State = adStateOpen Then rstAnexos.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
On Error GoTo Errado

    If SSTab1.Caption = "Anexos" Then
        If rstAnexos.State = adStateOpen Then rstAnexos.Close
        rstAnexos.Open "select * from PeqCompras_Anexos where id_PeqCompras=" & rstPeqCompras!IDPeqCompras, cnn, adOpenKeyset, adLockOptimistic
        Set DataGrid2.DataSource = rstAnexos
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

