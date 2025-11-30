VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmFundoFixo 
   Caption         =   "Fundo Fixo"
   ClientHeight    =   10350
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14985
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   182.563
   ScaleMode       =   6  'Millimeter
   ScaleWidth      =   264.319
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton btnImprimirRecibos 
      Caption         =   "Imprimir recibos"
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
      Left            =   1920
      TabIndex        =   29
      Top             =   9840
      Width           =   1695
   End
   Begin VB.CommandButton btnTravar 
      Caption         =   "Aprovar"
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
      TabIndex        =   27
      Top             =   9840
      Width           =   975
   End
   Begin VB.CommandButton btnImprimirResumo 
      Caption         =   "Imprimir resumo"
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
      TabIndex        =   26
      Top             =   9840
      Width           =   1695
   End
   Begin VB.TextBox txtSaldo 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10695
      Locked          =   -1  'True
      TabIndex        =   24
      Top             =   9720
      Width           =   1815
   End
   Begin VB.TextBox txtSomaCem 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   12975
      Locked          =   -1  'True
      TabIndex        =   22
      Top             =   8400
      Width           =   1815
   End
   Begin VB.TextBox txtSomaFlot 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   12975
      Locked          =   -1  'True
      TabIndex        =   20
      Top             =   8040
      Width           =   1815
   End
   Begin VB.TextBox txtSomaEng 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   12975
      Locked          =   -1  'True
      TabIndex        =   18
      Top             =   7680
      Width           =   1815
   End
   Begin VB.TextBox txtSomaMec 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9375
      Locked          =   -1  'True
      TabIndex        =   16
      Top             =   8400
      Width           =   1815
   End
   Begin VB.TextBox txtSomaIat 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9375
      Locked          =   -1  'True
      TabIndex        =   14
      Top             =   8040
      Width           =   1815
   End
   Begin VB.TextBox txtTotalGastos 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   10695
      Locked          =   -1  'True
      TabIndex        =   12
      Top             =   9360
      Width           =   1815
   End
   Begin VB.TextBox txtSomaDiarias 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9375
      Locked          =   -1  'True
      TabIndex        =   10
      Top             =   8775
      Width           =   1815
   End
   Begin MSDataGridLib.DataGrid dtgEletrica 
      Height          =   2295
      Left            =   120
      TabIndex        =   0
      Top             =   480
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "Elétrica"
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "Id"
         Caption         =   "Id"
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
      BeginProperty Column02 
         DataField       =   "Area"
         Caption         =   "Area"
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
         DataField       =   "Fornecedor"
         Caption         =   "Fornecedor"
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
         DataField       =   "Serviço"
         Caption         =   "Serviço"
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
         DataField       =   "Justificativa"
         Caption         =   "Justificativa"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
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
            ColumnWidth     =   16,14
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   21,17
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   28,31
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   52,92
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   21,17
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtSomaEletrica 
      Alignment       =   1  'Right Justify
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9375
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   7680
      Width           =   1815
   End
   Begin MSDataGridLib.DataGrid dtgInstrumentacao 
      Height          =   2295
      Left            =   120
      TabIndex        =   2
      Top             =   2880
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "Instrumentação"
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "Id"
         Caption         =   "Id"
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
      BeginProperty Column02 
         DataField       =   "Area"
         Caption         =   "Area"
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
         DataField       =   "Fornecedor"
         Caption         =   "Fornecedor"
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
         DataField       =   "Serviço"
         Caption         =   "Serviço"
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
         DataField       =   "Justificativa"
         Caption         =   "Justificativa"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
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
            ColumnWidth     =   16,14
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   21,17
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   28,31
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   52,92
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   21,17
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dtgMecanica 
      Height          =   2295
      Left            =   120
      TabIndex        =   3
      Top             =   5280
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "Mecânica"
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "Id"
         Caption         =   "Id"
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
      BeginProperty Column02 
         DataField       =   "Area"
         Caption         =   "Area"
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
         DataField       =   "Fornecedor"
         Caption         =   "Fornecedor"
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
         DataField       =   "Serviço"
         Caption         =   "Serviço"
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
         DataField       =   "Justificativa"
         Caption         =   "Justificativa"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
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
            ColumnWidth     =   16,14
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   21,17
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   28,31
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   52,92
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   21,17
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dtgEngenharia 
      Height          =   2295
      Left            =   7560
      TabIndex        =   4
      Top             =   480
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "Engenharia"
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "Id"
         Caption         =   "Id"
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
      BeginProperty Column02 
         DataField       =   "Area"
         Caption         =   "Area"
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
         DataField       =   "Fornecedor"
         Caption         =   "Fornecedor"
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
         DataField       =   "Serviço"
         Caption         =   "Serviço"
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
         DataField       =   "Justificativa"
         Caption         =   "Justificativa"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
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
            ColumnWidth     =   16,14
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   21,17
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   28,31
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   52,92
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   21,17
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dtgFlotacao 
      Height          =   2295
      Left            =   7560
      TabIndex        =   5
      Top             =   2880
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "Henry Borden"
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "Id"
         Caption         =   "Id"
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
      BeginProperty Column02 
         DataField       =   "Area"
         Caption         =   "Area"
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
         DataField       =   "Fornecedor"
         Caption         =   "Fornecedor"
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
         DataField       =   "Serviço"
         Caption         =   "Serviço"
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
         DataField       =   "Justificativa"
         Caption         =   "Justificativa"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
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
            ColumnWidth     =   16,14
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   21,17
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   28,31
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   52,92
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   21,17
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dtgCem 
      Height          =   2295
      Left            =   7560
      TabIndex        =   6
      Top             =   5280
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "Cem"
      ColumnCount     =   7
      BeginProperty Column00 
         DataField       =   "Id"
         Caption         =   "Id"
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
      BeginProperty Column02 
         DataField       =   "Area"
         Caption         =   "Area"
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
         DataField       =   "Fornecedor"
         Caption         =   "Fornecedor"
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
         DataField       =   "Serviço"
         Caption         =   "Serviço"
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
         DataField       =   "Justificativa"
         Caption         =   "Justificativa"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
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
            ColumnWidth     =   16,14
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   21,17
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   28,31
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   52,92
         EndProperty
         BeginProperty Column06 
            Alignment       =   1
            ColumnWidth     =   21,17
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dtgDiarias 
      Height          =   2055
      Left            =   120
      TabIndex        =   9
      Top             =   7680
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   3625
      _Version        =   393216
      AllowUpdate     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   1
      FormatLocked    =   -1  'True
      AllowAddNew     =   -1  'True
      AllowDelete     =   -1  'True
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
      Caption         =   "Diárias"
      ColumnCount     =   6
      BeginProperty Column00 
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
      BeginProperty Column01 
         DataField       =   "Area"
         Caption         =   "Area"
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
         DataField       =   "Serviços"
         Caption         =   "Serviços"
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
         DataField       =   "QuantidadeProfissionais"
         Caption         =   "Quant."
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
         DataField       =   "QuantidadeDias"
         Caption         =   "Dias"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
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
            ColumnWidth     =   30,69
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   15,08
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   52,92
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   15,08
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   15,08
         EndProperty
         BeginProperty Column05 
            Alignment       =   1
            Locked          =   -1  'True
            ColumnWidth     =   24,87
         EndProperty
      EndProperty
   End
   Begin VB.Label lblAprovado 
      AutoSize        =   -1  'True
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7680
      TabIndex        =   28
      Top             =   10080
      Width           =   75
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      Caption         =   "Saldo disponivel"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7680
      TabIndex        =   25
      Top             =   9720
      Width           =   1770
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      Caption         =   "Cem"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   11520
      TabIndex        =   23
      Top             =   8400
      Width           =   480
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Henry Borden"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   11520
      TabIndex        =   21
      Top             =   8040
      Width           =   1440
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      Caption         =   "Engenharia"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   11520
      TabIndex        =   19
      Top             =   7680
      Width           =   1200
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      Caption         =   "Mecânica"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7680
      TabIndex        =   17
      Top             =   8400
      Width           =   1020
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      Caption         =   "Instrumentação"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7680
      TabIndex        =   15
      Top             =   8040
      Width           =   1590
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Total de previsão de gastos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7680
      TabIndex        =   13
      Top             =   9360
      Width           =   2955
   End
   Begin VB.Label lblDiarias 
      Caption         =   "Diárias"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7680
      TabIndex        =   11
      Top             =   8775
      Width           =   1095
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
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
      Left            =   240
      TabIndex        =   8
      Top             =   120
      Width           =   90
   End
   Begin VB.Label lblEletrica 
      Caption         =   "Elétrica"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7680
      TabIndex        =   7
      Top             =   7680
      Width           =   1095
   End
End
Attribute VB_Name = "frmFundoFixo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim sglSomaEletrica As Single
Dim sglSomaIat As Single
Dim sglSomaMec As Single
Dim sglSomaEng As Single
Dim sglSomaFlot As Single
Dim sglSomaCem As Single
Dim sglSomaDiarias As Single
Dim sglDiariasEle As Single
Dim sgldiariasiat As Single
Dim sgldiariasmec As Single
Dim sgldiariaseng As Single

Private Sub btnImprimirRecibos_Click()
On Error GoTo Errado

    rstReciboAdiantamento.Open "select * from RecidoAdiantamentoFR where data='" & dateFechamento & "'", cnn, adOpenStatic, adLockReadOnly
    Set rptReciboAdiantamento.DataSource = rstReciboAdiantamento
    rptReciboAdiantamento.Show vbModal, Me
    rstReciboAdiantamento.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub btnImprimirResumo_Click()
On Error GoTo Errado
Dim rst As New ADODB.Recordset
'define as variáveis usadas no projeto
  Dim strSQL As String
  Dim oConn As New ADODB.Connection
  Dim oRS As New ADODB.Recordset
  
  oConn.CursorLocation = adUseClient
  'estou usando a conexão que ja foi criada no dataenvironment
  oConn.ConnectionString = "Provider=MSDataShape.1;Data " & cStringConnect
  'abre a conexão com o banco de dados
  oConn.Open
  'Monta select para o relatório com atividade
   strSelectRel = "select * from prevcompras where data='" & dateFechamento & "'"
  
  'define o comando SHAPE
  strSQL = "SHAPE { "
  strSQL = strSQL & strSelectRel
  strSQL = strSQL & "} AS cmdPlanejamentoDetalhe "
  strSQL = strSQL & "COMPUTE cmdPlanejamentoDetalhe BY 'Area'"
  oRS.Open strSQL, oConn, adOpenForwardOnly
  

    rptResumoFechamento.Sections("PageHeader").Controls("label21").Caption = Me.Label1.Caption
    rptResumoFechamento.Sections("ReportFooter").Controls("lblcomprasele").Caption = txtSomaEletrica
    rptResumoFechamento.Sections("ReportFooter").Controls("lblcomprasiat").Caption = txtSomaIat
    rptResumoFechamento.Sections("ReportFooter").Controls("lblcomprasmec").Caption = txtSomaMec
    rptResumoFechamento.Sections("ReportFooter").Controls("lblcompraseng").Caption = txtSomaEng
    rptResumoFechamento.Sections("ReportFooter").Controls("lblcomprasflot").Caption = txtSomaFlot
    rptResumoFechamento.Sections("ReportFooter").Controls("lblcomprascem").Caption = txtSomaCem
    
    rptResumoFechamento.Sections("ReportFooter").Controls("lbltotalcompras").Caption = _
    Format(sglSomaEletrica + sglSomaIat + sglSomaMec + sglSomaEng + sglSomaFlot + sglSomaCem, "currency")
'CALCULA DIARIAS
    rst.Open "select sum(valor) from prevdiarias where area='ELE' and data='" & dateFechamento & _
    "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sglDiariasEle = rst(0)
    rst.Close
    rst.Open "select sum(valor) from prevdiarias where area='IAT' and data='" & dateFechamento & _
    "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sgldiariasiat = rst(0)
    rst.Close
    rst.Open "select sum(valor) from prevdiarias where area='MEC' and data='" & dateFechamento & _
    "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sgldiariasmec = rst(0)
    rst.Close
    rst.Open "select sum(valor) from prevdiarias where area='ENG' and data='" & dateFechamento & _
    "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sgldiariaseng = rst(0)
    rst.Close

    rptResumoFechamento.Sections("ReportFooter").Controls("lbldiariasele").Caption = Format(sglDiariasEle, "currency")
    rptResumoFechamento.Sections("ReportFooter").Controls("lbldiariasiat").Caption = Format(sgldiariasiat, "currency")
    rptResumoFechamento.Sections("ReportFooter").Controls("lbldiariasmec").Caption = Format(sgldiariasmec, "currency")
    rptResumoFechamento.Sections("ReportFooter").Controls("lbldiariaseng").Caption = Format(sgldiariaseng, "currency")
    rptResumoFechamento.Sections("ReportFooter").Controls("lblTotalDiarias").Caption = _
    Format(sglDiariasEle + sgldiariasiat + sgldiariasmec + sgldiariaseng, "currency")
    
    rptResumoFechamento.Sections("ReportFooter").Controls("lblTotalgeral").Caption = _
    Format(sglDiariasEle + sgldiariasiat + sgldiariasmec + sgldiariaseng + sglSomaEletrica + sglSomaIat + _
    sglSomaMec + sglSomaEng + sglSomaFlot + sglSomaCem, "currency")
    
    rptResumoFechamento.Sections("ReportFooter").Controls("lblSaldo").Caption = _
    Format(sglValorDisponivel - (sglDiariasEle + sgldiariasiat + sgldiariasmec + sgldiariaseng + sglSomaEletrica + sglSomaIat + _
    sglSomaMec + sglSomaEng + sglSomaFlot + sglSomaCem), "currency")
    
        If txtSaldo < 0 Then
             rptResumoFechamento.Sections("ReportFooter").Controls("lblSaldo").ForeColor = vbRed
        Else
            rptResumoFechamento.Sections("ReportFooter").Controls("lblSaldo").ForeColor = vbBlack
        End If

  'atribui o recordset gerado ao datareport
    If oRS.EOF = False Then
        Set rptResumoFechamento.DataSource = oRS
        rptResumoFechamento.Show vbModal, Me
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


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub btnTravar_Click()
On Error GoTo Errado
Dim rst As New ADODB.Recordset

    If cGrupoUsuario <> "COORDENADORES" Then
        MsgBox "Somente a Gerência pode aprovar o Planejamento de Fundo Fixo"
        Exit Sub
    End If

    If MsgBox("Depois de aprovado, este Planejamento não poderá mais ser editado." & vbCrLf & _
                "Tem certeza que deseja continuar a aprovação?", vbCritical + vbYesNo, "Fundo Fixo") = vbNo Then
        Exit Sub
    Else
        GerarRecibos
        
        rst.Open "select * from valordisponivel where data='" & dateFechamento & "'", cnn, adOpenKeyset, adLockPessimistic
        
        rst!Aprovado = True
        rst!aprovadopor = cNomeUsuario
        rst.Update
        rst.Close
    End If
    
   If IsLoaded("frmListaFechamentos") Then
    rstFechamentos.Requery
   End If
   
   VerificaAprovacao
    
    If MsgBox("Aprovado com exito." & vbCrLf & "Deseja imprimir agora o resumo?", vbYesNo, "Fundo Fixo") = vbNo Then
        Exit Sub
    Else
        btnImprimirResumo_Click
   End If
   

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
   
End Sub

Private Sub dtgCem_OnAddNew()
On Error GoTo Errado

    rstCem!area = "CEM"
    rstCem!DATA = dateFecha

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgCem_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Errado

    AtualizaTotais

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

'On Error GoTo Errado
'
'Exit_SemErro:
'    Exit Sub
'Errado:
'    MsgBox Err.Description
'    Resume Exit_SemErro


Private Sub dtgDiarias_OnAddNew()
On Error GoTo Errado

    rstDiarias!DATA = dateFecha

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgDiarias_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Errado

    If dtgDiarias.Columns(3) <> "" And dtgDiarias.Columns(4) <> "" Then
        dtgDiarias.Columns(5) = ((dtgDiarias.Columns(3) * 35) * (dtgDiarias.Columns(4) - 1))
    End If

    AtualizaTotais

Exit_SemErro:
    Exit Sub
Errado:
    If Err.Number <> 6160 Then
        MsgBox Err.Description
        Resume Exit_SemErro
    Else
        AtualizaTotais
        Resume Exit_SemErro
    End If
End Sub

Private Sub dtgEletrica_OnAddNew()
On Error GoTo Errado

    rstEletrica!area = "ELE"
    rstEletrica!DATA = dateFecha

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub dtgEletrica_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Errado

    AtualizaTotais

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgEngenharia_OnAddNew()
On Error GoTo Errado

    rstEng!area = "ENG"
    rstEng!DATA = dateFecha

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgEngenharia_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Errado

    AtualizaTotais

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgFlotacao_OnAddNew()
On Error GoTo Errado

    rstFlot!area = "UHB"
    rstFlot!DATA = dateFecha

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgFlotacao_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Errado

    AtualizaTotais

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgInstrumentacao_OnAddNew()
On Error GoTo Errado

    rstIat!area = "IAT"
    rstIat!DATA = dateFecha

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgInstrumentacao_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Errado

    AtualizaTotais

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgMecanica_OnAddNew()
On Error GoTo Errado

    rstMec!area = "MEC"
    rstMec!DATA = dateFecha

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub dtgMecanica_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
On Error GoTo Errado

    AtualizaTotais

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim rst As New ADODB.Recordset
'compoe o cabeçalho

        If IsLoaded("frmListaFechamentos") Then
            rstPlanejamento.Open "select data from valordisponivel where data='" & TrataData(rstFechamentos!DATA) & "'", cnn, adOpenStatic, adLockReadOnly
        Else
            rstPlanejamento.Open "select max(data) as data from valordisponivel", cnn, adOpenStatic, adLockReadOnly
        End If
        
        If Not rstPlanejamento.EOF Then dateFechamento = rstPlanejamento!DATA
        rstPlanejamento.Close
        dateFecha = dateFechamento
        Label1.Caption = ""
        Label1 = "Planejamento do Fundo Fixo para o dia: - " & dateFechamento & " - "
        dateFechamento = Month(dateFechamento) & "/" & Day(dateFechamento) & "/" & Year(dateFechamento)
        
        sglValorDisponivel = 0
        rst.Open "select fechamento,valordisponivel from valordisponivel where data='" & dateFechamento & "'", cnn, adOpenStatic, adLockReadOnly
        If Not IsNull(rst(1)) Then sglValorDisponivel = rst(1)
        Label1 = Label1.Caption & rst(0) & " - Valor disponivel = " & Format(sglValorDisponivel, "currency")
        rst.Close
        
'acerta diarias
    With rstDiarias
    .CursorLocation = adUseClient
    .ActiveConnection = cnn
    .Source = "select * from prevdiarias where data='" & dateFechamento & "'"
    .LockType = adLockOptimistic
    .CursorType = adOpenKeyset
    .Open
    Set dtgDiarias.DataSource = rstDiarias
    End With
'acerta eletrica
    With rstEletrica
    .CursorLocation = adUseClient
    .Open "select * from PrevCompras where area='ELE' and data='" & dateFechamento & "'", cnn, adOpenKeyset, adLockOptimistic
    Set dtgEletrica.DataSource = rstEletrica
    End With
'acerta iat
    With rstIat
    .CursorLocation = adUseClient
    .Open "select * from PrevCompras where area='IAT' and data='" & dateFechamento & "'", cnn, adOpenKeyset, adLockOptimistic
    Set dtgInstrumentacao.DataSource = rstIat
    End With
'acerta mec
    With rstMec
    .CursorLocation = adUseClient
    .Open "select * from PrevCompras where area='MEC' and data='" & dateFechamento & "'", cnn, adOpenKeyset, adLockOptimistic
    Set dtgMecanica.DataSource = rstMec
    End With
'acerta ENG
    With rstEng
    .CursorLocation = adUseClient
    .Open "select * from PrevCompras where area='ENG' and data='" & dateFechamento & "'", cnn, adOpenKeyset, adLockOptimistic
    Set dtgEngenharia.DataSource = rstEng
    End With
'acerta flotação
    With rstFlot
    rstFlot.CursorLocation = adUseClient
    rstFlot.Open "select * from PrevCompras where area='UHB' and data='" & dateFechamento & "'", cnn, adOpenKeyset, adLockOptimistic
    Set dtgFlotacao.DataSource = rstFlot
    End With
'acerta cem
    With rstCem
    rstCem.CursorLocation = adUseClient
    rstCem.Open "select * from PrevCompras where area='CEM' and data='" & dateFechamento & "'", cnn, adOpenKeyset, adLockOptimistic
    Set dtgCem.DataSource = rstCem
    End With
        
    
    VerificaAprovacao
    AtualizaTotais

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
Function VerificaAprovacao()
Dim rst As New ADODB.Recordset
Dim blAprovado As Boolean
Dim objObjeto As Object
Dim strAprovador As String

blAprovado = False
'verifica se já foi aprovado
    rst.Open "select * from valordisponivel where data='" & dateFechamento & "'", cnn, adOpenStatic, adLockReadOnly
    If rst!Aprovado Then blAprovado = True
    If rst!aprovadopor <> "" Then strAprovador = rst!aprovadopor
    rst.Close
    
    If blAprovado Then
    
        btnTravar.Visible = False
        btnImprimirRecibos.Visible = True
        lblAprovado.Caption = "Aprovado por :- " & strAprovador
        
        For Each objObjeto In Me.Controls
            If TypeOf objObjeto Is DataGrid Then
                objObjeto.AllowAddNew = False
                objObjeto.AllowDelete = False
                objObjeto.AllowUpdate = False
                objObjeto.Enabled = False
            End If
        Next
    Else
        btnTravar.Visible = True
        btnImprimirRecibos.Visible = False
        lblAprovado.Caption = ""
        
        For Each objObjeto In Me.Controls
            If TypeOf objObjeto Is DataGrid Then
                objObjeto.AllowAddNew = True
                objObjeto.AllowDelete = True
                objObjeto.AllowUpdate = True
                objObjeto.Enabled = True
            End If
        Next
    End If

End Function
Function AtualizaTotais()
Dim rst As New ADODB.Recordset
 sglSomaEletrica = 0
 sglSomaIat = 0
 sglSomaMec = 0
 sglSomaEng = 0
 sglSomaFlot = 0
 sglSomaCem = 0
 sglSomaDiarias = 0

'acerta total eletrica
    rst.Open "select sum(valor) from prevcompras where area='ELE' and data='" & dateFechamento & "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sglSomaEletrica = rst(0)
    txtSomaEletrica = Format(sglSomaEletrica, "currency")
    rst.Close
'acerta total iat
    rst.Open "select sum(valor) from prevcompras where area='IAT' and data='" & dateFechamento & "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sglSomaIat = rst(0)
    txtSomaIat = Format(sglSomaIat, "currency")
    rst.Close
'acerta total MEC
    rst.Open "select sum(valor) from prevcompras where area='MEC' and data='" & dateFechamento & "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sglSomaMec = rst(0)
    txtSomaMec = Format(sglSomaMec, "currency")
    rst.Close
'acerta total eng
    rst.Open "select sum(valor) from prevcompras where area='ENG' and data='" & _
    dateFechamento & "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sglSomaEng = rst(0)
    txtSomaEng = Format(sglSomaEng, "currency")
    rst.Close
'acerta total flotação
    rst.Open "select sum(valor) from prevcompras where area='UHB' and data='" & _
    dateFechamento & "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sglSomaFlot = rst(0)
    txtSomaFlot = Format(sglSomaFlot, "currency")
    rst.Close
'acerta total cem
    rst.Open "select sum(valor) from prevcompras where area='CEM' and data='" & _
    dateFechamento & "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sglSomaCem = rst(0)
    txtSomaCem = Format(sglSomaCem, "currency")
    rst.Close
'acerta total diarias
    rst.Open "select sum(valor) from prevdiarias where data='" & dateFechamento & _
    "'", cnn, adOpenStatic, adLockReadOnly
    If Not IsNull(rst(0)) Then sglSomaDiarias = rst(0)
    txtSomaDiarias = Format(sglSomaDiarias, "currency")
    rst.Close
    
    
'Calcula total de gastos e saldo
    txtTotalGastos = Format(sglSomaDiarias + sglSomaEletrica + sglSomaIat + _
    sglSomaMec + sglSomaEng + sglSomaFlot + sglSomaCem, "currency")
    
    txtSaldo = Format(sglValorDisponivel - (sglSomaEletrica + sglSomaDiarias + sglSomaIat + _
    sglSomaMec + sglSomaEng + sglSomaFlot + sglSomaCem), "currency")
    
        If txtSaldo < 0 Then
            txtSaldo.ForeColor = vbRed
        Else
            txtSaldo.ForeColor = vbBlack
        End If

End Function
Function GerarRecibos()
Dim rst As New ADODB.Recordset
Dim rstResponsavel As New ADODB.Recordset

        'CALCULA DIARIAS
            rst.Open "select sum(valor) from prevdiarias where area='ELE' and data='" & dateFechamento & _
            "'", cnn, adOpenStatic, adLockReadOnly
            If Not IsNull(rst(0)) Then sglDiariasEle = rst(0)
            rst.Close
            rst.Open "select sum(valor) from prevdiarias where area='IAT' and data='" & dateFechamento & _
            "'", cnn, adOpenStatic, adLockReadOnly
            If Not IsNull(rst(0)) Then sgldiariasiat = rst(0)
            rst.Close
            rst.Open "select sum(valor) from prevdiarias where area='MEC' and data='" & dateFechamento & _
            "'", cnn, adOpenStatic, adLockReadOnly
            If Not IsNull(rst(0)) Then sgldiariasmec = rst(0)
            rst.Close
            rst.Open "select sum(valor) from prevdiarias where area='ENG' and data='" & dateFechamento & _
            "'", cnn, adOpenStatic, adLockReadOnly
            If Not IsNull(rst(0)) Then sgldiariaseng = rst(0)
            rst.Close
        'cria registro de recibos das diarias
        With rst
            .Open "select * from RecidoAdiantamentoFR", cnn, adOpenKeyset, adLockOptimistic
                If sglDiariasEle > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Eletrica'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Elétrica"
                        !Motivo = "Diarias"
                        !valor = sglDiariasEle
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
                If sgldiariasiat > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Instrumentação'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Instrumentação"
                        !Motivo = "Diarias"
                        !valor = sgldiariasiat
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
                If sgldiariasmec > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Mecanica'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Mecânica"
                        !Motivo = "Diarias"
                        !valor = sgldiariasmec
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
                If sgldiariaseng > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Engenharia'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Engenharia"
                        !Motivo = "Diarias"
                        !valor = sgldiariaseng
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
            .Close
        End With
        'cria registro de recibos das COMPRAS
        With rst
            .Open "select * from RecidoAdiantamentoFR", cnn, adOpenKeyset, adLockOptimistic
                If sglSomaEletrica > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Eletrica'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Elétrica"
                        !Motivo = "Compra de materiais "
                        !valor = sglSomaEletrica
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
                If sglSomaIat > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Instrumentação'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Instrumentação"
                        !Motivo = "Compra de materiais "
                        !valor = sglSomaIat
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
                If sglSomaMec > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Mecanica'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Mecânica"
                        !Motivo = "Compra de materiais "
                        !valor = sglSomaMec
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
                If sglSomaEng > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Engenharia'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Engenharia"
                        !Motivo = "Compra de materiais "
                        !valor = sglSomaEng
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
                If sglSomaFlot > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Usina Henry Borden'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Henry Borden"
                        !Motivo = "Compra de materiais "
                        !valor = sglSomaFlot
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
                If sglSomaCem > 0 Then
                rstResponsavel.Open "Select * from coordenadores where area='Cem'", cnn, adOpenStatic, adLockReadOnly
                    .AddNew
                        !DATA = dateFecha
                        !area = "Cem"
                        !Motivo = "Compra de materiais "
                        !valor = sglSomaCem
                        !responsavel = rstResponsavel!coordenador
                    .Update
                rstResponsavel.Close
                End If
            .Close
        End With

End Function

Function TrataData(dtData As Date)

        TrataData = Month(dtData) & "/" & Day(dtData) & "/" & Year(dtData)

End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

'atualiza os recordsets
    rstDiarias.Requery
    rstEletrica.Requery
    rstIat.Requery
    rstMec.Requery
    rstEng.Requery
    rstCem.Requery
    rstFlot.Requery
    
'fecha os recordsets
    rstDiarias.Close
    rstEletrica.Close
    rstIat.Close
    rstMec.Close
    rstEng.Close
    rstCem.Close
    rstFlot.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
