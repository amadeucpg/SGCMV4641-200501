VERSION 5.00
Begin VB.Form frmSplash 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   4710
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   7455
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4710
   ScaleWidth      =   7455
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.Frame fraMainFrame 
      Height          =   4590
      Left            =   45
      TabIndex        =   0
      Top             =   0
      Width           =   7380
      Begin VB.Image Image1 
         Height          =   1320
         Left            =   360
         Picture         =   "Splash.frx":0000
         Stretch         =   -1  'True
         Top             =   480
         Width           =   1560
      End
      Begin VB.Label lblProductName 
         AutoSize        =   -1  'True
         Caption         =   "SGCM"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   29.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   720
         Left            =   2430
         TabIndex        =   5
         Tag             =   "Product"
         Top             =   2160
         Width           =   1830
      End
      Begin VB.Label lblCompanyProduct 
         AutoSize        =   -1  'True
         Caption         =   "EMAE-Empresa Metropolitana de Águas e Energia"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1305
         Left            =   2520
         TabIndex        =   4
         Tag             =   "CompanyProduct"
         Top             =   480
         Width           =   4860
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblVersion 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Version-1.0"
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
         Left            =   5610
         TabIndex        =   3
         Tag             =   "Version"
         Top             =   2400
         Width           =   1395
      End
      Begin VB.Label lblWarning 
         Caption         =   "Atenção: este sistema depende da disponibilidade de acesso ao banco de dados no SQLServer em 172.16.4.90 (SISNET)."
         Height          =   555
         Left            =   180
         TabIndex        =   1
         Tag             =   "Warning"
         Top             =   3720
         Width           =   6975
      End
      Begin VB.Label lblCompany 
         Caption         =   "Direitos Autorais:-  EMAE"
         Height          =   255
         Left            =   4710
         TabIndex        =   2
         Tag             =   "Company"
         Top             =   3330
         Width           =   1815
      End
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    lblVersion.Caption = "Versão:- " & App.Major & "." & App.Minor & "." & App.Revision
End Sub

