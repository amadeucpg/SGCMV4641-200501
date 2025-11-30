VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmRelatorioEntrega 
   Caption         =   "Guia de entrega de serviços"
   ClientHeight    =   7890
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11715
   Icon            =   "RelatorioEntrega.frx":0000
   LinkTopic       =   "Form2"
   ScaleHeight     =   7890
   ScaleWidth      =   11715
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtData 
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
      ForeColor       =   &H00C00000&
      Height          =   195
      Left            =   10320
      Locked          =   -1  'True
      TabIndex        =   46
      Top             =   120
      Width           =   1335
   End
   Begin VB.CommandButton btnPesquisarDestino 
      Caption         =   "...."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   10560
      TabIndex        =   44
      Top             =   360
      Width           =   495
   End
   Begin VB.TextBox txtDestinatario 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   315
      Left            =   6240
      Locked          =   -1  'True
      TabIndex        =   34
      Top             =   360
      Width           =   4095
   End
   Begin VB.TextBox txtEmitente 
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
      ForeColor       =   &H00C00000&
      Height          =   195
      Left            =   6000
      Locked          =   -1  'True
      TabIndex        =   33
      Top             =   120
      Width           =   3975
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5775
      Left            =   150
      TabIndex        =   8
      Top             =   1320
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   10186
      _Version        =   393216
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
      TabCaption(0)   =   "Dados do serviço"
      TabPicture(0)   =   "RelatorioEntrega.frx":08CA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label9"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label12"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label11"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label10"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label8"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label7"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label6"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label5"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label4"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label3"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Text1"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "txtRelatorio"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "txtDescricao"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "txtEquipamento"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "txtUnidade"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "txtEstrutura"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "txtSolicitante"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "txtConclusao"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "txtEmissao"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "txtPedido"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Frame2"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).ControlCount=   21
      TabCaption(1)   =   "Detalhamento das atividades"
      TabPicture(1)   =   "RelatorioEntrega.frx":08E6
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "dtgAtividades"
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "Anexos"
      TabPicture(2)   =   "RelatorioEntrega.frx":0902
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "FrameDocumentos"
      Tab(2).ControlCount=   1
      Begin VB.Frame FrameDocumentos 
         BorderStyle     =   0  'None
         Height          =   5295
         Left            =   -74880
         TabIndex        =   49
         Top             =   360
         Width           =   11220
         Begin VB.CommandButton btnAbrirDoc 
            Caption         =   "Visualizar Documento"
            Height          =   495
            Left            =   5453
            Picture         =   "RelatorioEntrega.frx":091E
            TabIndex        =   50
            ToolTipText     =   "Abre documento"
            Top             =   4800
            Width           =   1095
         End
         Begin MSDataGridLib.DataGrid DataGrid2 
            Bindings        =   "RelatorioEntrega.frx":11E8
            Height          =   4335
            Left            =   30
            TabIndex        =   51
            Top             =   0
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   7646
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
                  ColumnWidth     =   4500,284
               EndProperty
               BeginProperty Column02 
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
            Top             =   4920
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
      Begin VB.Frame Frame2 
         Height          =   1575
         Left            =   120
         TabIndex        =   35
         Top             =   4140
         Width           =   11175
         Begin VB.TextBox txtAceita 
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
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1035
            Locked          =   -1  'True
            TabIndex        =   39
            Top             =   120
            Width           =   1335
         End
         Begin VB.TextBox txtRecusa 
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
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   3735
            Locked          =   -1  'True
            TabIndex        =   38
            Top             =   120
            Width           =   1335
         End
         Begin VB.TextBox txtComentarios 
            Appearance      =   0  'Flat
            BackColor       =   &H8000000F&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00C00000&
            Height          =   795
            Left            =   120
            Locked          =   -1  'True
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   37
            Top             =   600
            Width           =   10935
         End
         Begin VB.TextBox txtResp 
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
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   6675
            Locked          =   -1  'True
            TabIndex        =   36
            Top             =   120
            Width           =   4215
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "Aceito em:"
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
            Top             =   120
            Width           =   915
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            Caption         =   "Recusado em:"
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
            Left            =   2520
            TabIndex        =   42
            Top             =   120
            Width           =   1230
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            Caption         =   "COMENTÁRIOS"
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
            TabIndex        =   41
            Top             =   360
            Width           =   1365
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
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
            Height          =   195
            Left            =   6120
            TabIndex        =   40
            Top             =   120
            Width           =   360
         End
      End
      Begin VB.TextBox txtPedido 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "pedn"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   120
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   1020
         Width           =   975
      End
      Begin VB.TextBox txtEmissao 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "pedd"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   1440
         Locked          =   -1  'True
         TabIndex        =   17
         Top             =   1020
         Width           =   1215
      End
      Begin VB.TextBox txtConclusao 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "fecha"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   3000
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   1020
         Width           =   1215
      End
      Begin VB.TextBox txtSolicitante 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "PEDS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   4920
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   1020
         Width           =   975
      End
      Begin VB.TextBox txtEstrutura 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "USINA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   6360
         Locked          =   -1  'True
         TabIndex        =   14
         Top             =   1020
         Width           =   975
      End
      Begin VB.TextBox txtUnidade 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "UNIDADE"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   7800
         Locked          =   -1  'True
         TabIndex        =   13
         Top             =   1020
         Width           =   975
      End
      Begin VB.TextBox txtEquipamento 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "EQUIPAMENTO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   1785
         Locked          =   -1  'True
         TabIndex        =   12
         Top             =   1380
         Width           =   7335
      End
      Begin VB.TextBox txtDescricao 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         DataField       =   "DESC1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   795
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   11
         Top             =   1980
         Width           =   11055
      End
      Begin VB.TextBox txtRelatorio 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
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
         ForeColor       =   &H00C00000&
         Height          =   915
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   10
         Top             =   3180
         Width           =   11055
      End
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         DataField       =   "ARQUIVO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   9120
         Locked          =   -1  'True
         TabIndex        =   9
         Top             =   1020
         Width           =   1335
      End
      Begin MSDataGridLib.DataGrid dtgAtividades 
         Height          =   4935
         Left            =   -74880
         TabIndex        =   29
         Top             =   780
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   8705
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
         Caption         =   "Detalhamento das Atividades"
         ColumnCount     =   12
         BeginProperty Column00 
            DataField       =   "ODS"
            Caption         =   "ODS"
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
            DataField       =   "ATIVIDADE"
            Caption         =   "ATIVIDADE"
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
         BeginProperty Column03 
            DataField       =   "RESP PN"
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
         BeginProperty Column04 
            DataField       =   "DATA SOLIC"
            Caption         =   "DATA SOLIC"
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
            DataField       =   "DATA PN"
            Caption         =   "DATA PN"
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
            DataField       =   "DURACAO"
            Caption         =   "DURACAO"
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
            DataField       =   "CONCLUÍDO"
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
         BeginProperty Column08 
            DataField       =   "OBSERVAÇÃO"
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
         BeginProperty Column09 
            DataField       =   "DEPENDENTE"
            Caption         =   "DEPENDENTE"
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
            DataField       =   "TEMSUBATIV"
            Caption         =   "TEMSUBATIV"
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
            DataField       =   "USERS_ABERTAS"
            Caption         =   "USERS_ABERTAS"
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
               ColumnWidth     =   929,764
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   4500,284
            EndProperty
            BeginProperty Column03 
               Object.Visible         =   -1  'True
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column04 
               Object.Visible         =   0   'False
               ColumnWidth     =   1739,906
            EndProperty
            BeginProperty Column05 
               Object.Visible         =   0   'False
               ColumnWidth     =   1739,906
            EndProperty
            BeginProperty Column06 
               Object.Visible         =   0   'False
               ColumnWidth     =   915,024
            EndProperty
            BeginProperty Column07 
               ColumnWidth     =   1005,165
            EndProperty
            BeginProperty Column08 
               ColumnWidth     =   4500,284
            EndProperty
            BeginProperty Column09 
               Object.Visible         =   0   'False
               ColumnWidth     =   1184,882
            EndProperty
            BeginProperty Column10 
               Object.Visible         =   0   'False
               ColumnWidth     =   1110,047
            EndProperty
            BeginProperty Column11 
               Object.Visible         =   0   'False
               ColumnWidth     =   1739,906
            EndProperty
         EndProperty
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "PEDIDO:"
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
         TabIndex        =   28
         Top             =   780
         Width           =   780
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "DATA EMISSÃO:"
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
         Left            =   1440
         TabIndex        =   27
         Top             =   780
         Width           =   1455
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "DATA CONCLUSÃO:"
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
         Left            =   3000
         TabIndex        =   26
         Top             =   780
         Width           =   1755
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "SOLICITANTE:"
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
         Left            =   4920
         TabIndex        =   25
         Top             =   780
         Width           =   1290
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         Caption         =   "ESTRUTURA:"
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
         Left            =   6360
         TabIndex        =   24
         Top             =   780
         Width           =   1215
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         Caption         =   "UNIDADE:"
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
         Left            =   7800
         TabIndex        =   23
         Top             =   780
         Width           =   915
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         Caption         =   "EQUIPAMENTO:"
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
         TabIndex        =   22
         Top             =   1380
         Width           =   1425
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         Caption         =   "DESCRIÇÃO:"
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
         TabIndex        =   21
         Top             =   1740
         Width           =   1140
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         Caption         =   "RELATÓRIO DOS SERVIÇOS EXECUTADOS:"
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
         TabIndex        =   20
         Top             =   2940
         Width           =   3885
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         Caption         =   "RESPONSÁVEL:"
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
         Left            =   9120
         TabIndex        =   19
         Top             =   780
         Width           =   1425
      End
   End
   Begin VB.Frame Frame1 
      Height          =   735
      Left            =   120
      TabIndex        =   4
      Top             =   7080
      Width           =   11415
      Begin VB.CommandButton btnAcao 
         Caption         =   "Mudar Detinatario"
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
         Left            =   2400
         TabIndex        =   48
         Top             =   240
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.CommandButton btnAcao 
         Caption         =   "Reabrir ODS"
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
         Left            =   4200
         TabIndex        =   47
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton btnAcao 
         Caption         =   "Enviar"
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
         Left            =   6000
         TabIndex        =   7
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton btnAcao 
         Caption         =   "Imprimir"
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
         Left            =   7800
         TabIndex        =   6
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton btnAcao 
         Caption         =   "Sair"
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
         Index           =   3
         Left            =   9600
         TabIndex        =   5
         Top             =   240
         Width           =   1695
      End
   End
   Begin VB.TextBox txtManutencao 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "MANUTENÇÃO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   360
      Left            =   7620
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   840
      Width           =   3855
   End
   Begin VB.TextBox txtOds 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      DataField       =   "ods"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   360
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   750
      Width           =   1455
   End
   Begin VB.TextBox txtRegDestinatario 
      Height          =   285
      Left            =   3360
      Locked          =   -1  'True
      TabIndex        =   45
      Top             =   840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      Caption         =   "PARA:"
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
      Left            =   5640
      TabIndex        =   32
      Top             =   360
      Width           =   570
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      Caption         =   "DE:"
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
      TabIndex        =   31
      Top             =   120
      Width           =   330
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      Caption         =   "Tipo de Manutenção"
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
      Left            =   4920
      TabIndex        =   30
      Top             =   840
      Width           =   2460
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "ODS nº:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   120
      TabIndex        =   3
      Top             =   720
      Width           =   1395
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Guia de Entrega de Serviço"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   150
      TabIndex        =   0
      Top             =   120
      Width           =   4830
   End
End
Attribute VB_Name = "frmRelatorioEntrega"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rst As New ADODB.Recordset
Dim booAlteraDestino As Boolean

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

Private Sub btnAcao_Click(Index As Integer)
On Error GoTo Errado
Dim rstAtualiza As ADODB.Recordset

    Select Case Index
        Case Is = 0 'Reabrir ods
            If Not cPlanejamento Then
                MsgBox "Voce não tem permissão para reabrir uma ODS."
                Exit Sub
            Else
                Set rstAtualiza = New ADODB.Recordset
                With rstAtualiza
                    'atualiza a ods
                    .Open "select fecha, relemitido,recusada from ods where ods=" & txtOds, cnn, adOpenKeyset, adLockOptimistic
                    !relemitido = False
                    !recusada = False
                    !FECHA = Null
                    .UpdateBatch adAffectCurrent
                    .Close
                    'atualiza o pedido, quando houver
                    If Me.txtPedido <> "" Then
                        If IsNumeric(Me.txtPedido) Then
                            .Open "SELECT * FROM pedidoslt WHERE PEDIDO = " & txtPedido & " and deptosolicitante='" & txtSolicitante & "'", cnn, adOpenKeyset, adLockPessimistic
                    
                            If Not .EOF Then
                                !datarr = Null
                                .Update
                            End If
                            
                            .Close
                        End If
                    End If
                End With
                Set rstAtualiza = Nothing
                
                MsgBox "ODS reaberta com sucesso."
                
                Unload Me
            End If
        Case Is = 1 'Enviar guia de entrega
            If Not cPlanejamento Then
                MsgBox "Voce não tem permissão para enviar Guias de Entrega."
                Exit Sub
            Else
            
                If txtRegDestinatario = "" Then
                    MsgBox "Voce tem que escolher um destintário para esta guia de entrega."
                    txtDestinatario.BackColor = vbYellow
                    Exit Sub
                End If
                
                If MsgBox("Deseja realmente enviar esta guia de entrega para " & txtDestinatario & " ?", vbInformation + vbYesNo, "Pergunta") = vbNo Then
                    Exit Sub
                Else
                    Set rstAtualiza = New ADODB.Recordset
                    With rstAtualiza
                        .Open "select * from relatorioods", cnn, adOpenKeyset, adLockOptimistic
                        .AddNew
                        !ODS = Trim(txtOds)
                        !DATA = Date
                        !emitente = Trim(cNomeUsuario)
                        !regdestinatario = Trim(txtRegDestinatario)
                        !destinatario = Trim(txtDestinatario)
                        .UpdateBatch adAffectCurrent
                        .Close
                        
                        .Open "select relemitido from ods where ods=" & txtOds, cnn, adOpenKeyset, adLockOptimistic
                        !relemitido = True
                        .UpdateBatch adAffectCurrent
                        .Close
                    End With
                    Set rstAtualiza = Nothing
                        MsgBox "Guia de entrega enviada com sucesso."
                        
                        Unload Me
                        
                End If
            End If
        
        Case Is = 2 'Imprimir
            Dim strSelectRel As String
            
            Dim strSQL As String
            Dim oConn As New ADODB.Connection
            Dim oRS As New ADODB.Recordset
            
            oConn.CursorLocation = adUseClient
            'estou usando a conexão que ja foi criada no dataenvironment
            oConn.ConnectionString = cStringConnectShape
            'abre a conexão com o banco de dados
            oConn.Open
            'Monta select para o relatório com atividade
            strSelectRel = "SELECT RelatorioOds.ID, RelatorioOds.Data, RelatorioOds.Emitente, RelatorioOds.RegDestinatario, RelatorioOds.Destinatario, RelatorioOds.Aceite, RelatorioOds.Recusa, RelatorioOds.RegResp, RelatorioOds.Resp, RelatorioOds.Comentarios, ODS.*"
            strSelectRel = strSelectRel & " FROM RelatorioOds INNER JOIN ODS ON RelatorioOds.Ods = ODS.ODS"
            strSelectRel = strSelectRel & " Where ods.ods=" & txtOds
              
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
            
            'atribui o recordset gerado ao datareport e define alguns dados ao rodapé do relatório
            If oRS.EOF = False Then
            
                Set rptRelOdsItens.DataSource = oRS
                
                rptRelOdsItens.Sections("section2").Controls("lbltitulo").Caption = "Guia de Entrega de Serviços"
                rptRelOdsItens.Sections("section5").Controls("lblemitente").Caption = oRS!emitente & "     em   " & oRS!DATA
                rptRelOdsItens.Sections("section5").Controls("lbldestinatario").Caption = oRS!destinatario
                
                If Not IsNull(oRS!aceite) Then
                    rptRelOdsItens.Sections("section5").Controls("lblaprovacao").Caption = "Aceita em:   " & oRS!aceite & "   Por:   " & oRS!resp
                    rptRelOdsItens.Sections("section5").Controls("lblComentario").Caption = "Comentários:" & vbCrLf & oRS!comentarios
                ElseIf Not IsNull(oRS!recusa) Then
                    rptRelOdsItens.Sections("section5").Controls("lblaprovacao").Caption = "Recusada em:   " & oRS!recusa & "   Por:   " & oRS!resp
                    rptRelOdsItens.Sections("section5").Controls("lblComentario").Caption = "Motivo:" & vbCrLf & oRS!comentarios
                Else
                    rptRelOdsItens.Sections("section5").Controls("lblaprovacao").Caption = "Aguardando avaliação do destinatário."
                End If
                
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
        
        Case Is = 3 'sair
            Unload Me
            
        Case Is = 4 'mudar destinatário
            If Not booAlteraDestino Then
                booAlteraDestino = True
                btnPesquisarDestino.Visible = True
                txtDestinatario.BackColor = vbGreen
                btnAcao(4).Caption = "Reenviar guia"
            Else
                booAlteraDestino = False
                Set rstAtualiza = New ADODB.Recordset
                With rstAtualiza
                    .Open "select regdestinatario,destinatario from relatorioods where id=" & rstGuiaEntrega!ID, cnn, adOpenKeyset, adLockOptimistic
                    !regdestinatario = Trim(txtRegDestinatario)
                    !destinatario = Trim(txtDestinatario)
                    .UpdateBatch adAffectCurrent
                    .Close
                    .Open "select recusada from ods where ods=" & txtOds, cnn, adOpenKeyset, adLockOptimistic
                    If !recusada Then
                        !recusada = False
                        .UpdateBatch adAffectCurrent
                    End If
                    .Close
                End With
                Set rstAtualiza = Nothing
                MsgBox "Guia de entrega enviada para o novo destinatário com sucesso."
                booAlteraDestino = False
                Unload Me
            End If
            
    End Select

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub btnPesquisarDestino_Click()
On Error GoTo Errado

    frmPesqDestinatario.Show vbModal, Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim objObjeto As Object

    With Me
        If booVerguia Then
            .txtDestinatario.DataField = "Destinatario"
            .txtRegDestinatario.DataField = "RegDestinatario"
            .txtEmitente.DataField = "Emitente"
            .txtComentarios.DataField = "Comentarios"
            .txtAceita.DataField = "Aceite"
            .txtRecusa.DataField = "Recusa"
            .txtResp.DataField = "Resp"
            .txtData.DataField = "Data"
            .btnAcao(1).Visible = False
            .btnPesquisarDestino.Visible = False
            booAlteraDestino = False
        Else
            .btnAcao(2).Visible = False
        End If
    
        For Each objObjeto In .Controls
            If TypeOf objObjeto Is TextBox Then
                Set objObjeto.DataSource = rstGuiaEntrega
            End If
        Next
    End With

    'Verifica se recusada sem tratativa
    If rstGuiaEntrega!relemitido And rstGuiaEntrega!recusada Then
        btnAcao(0).Visible = True
        btnAcao(4).Visible = True
    Else
        btnAcao(0).Visible = False
    End If

    rst.Open "select * from ods_itens where ods=" & rstGuiaEntrega!ODS & "order by atividade", cnn, adOpenStatic, adLockReadOnly

    Set dtgAtividades.DataSource = rst
    
    'Acerto os documentos relacionados a ODS
    cSQL = "SELECT * FROM ODS_DOCUMENTOS WHERE ODS=" & rstGuiaEntrega!ODS & " order by id"
    Adodc8.ConnectionString = cStringConnect
    Adodc8.RecordSource = cSQL
    Adodc8.Refresh

    
    If txtRecusa = "" Then
        Label15.Visible = False
    End If
    
    If txtAceita = "" Then
        Label14.Visible = False
    End If
    
    If (txtRecusa = "" And txtAceita = "") Then
        Label17.Visible = False
        If booVerguia Then btnAcao(4).Visible = True
    End If
    
    Me.SSTab1.Tab = 0

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro


End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    rst.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
