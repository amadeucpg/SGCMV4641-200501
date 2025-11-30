VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmCalendarioAnual 
   Caption         =   "Calendario Anual"
   ClientHeight    =   6840
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   13020
   Icon            =   "CalendarioAnual.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6840
   ScaleWidth      =   13020
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.MonthView MonthView1 
      Height          =   6660
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   12870
      _ExtentX        =   22701
      _ExtentY        =   11748
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MonthColumns    =   4
      MonthRows       =   3
      MonthBackColor  =   -2147483645
      MultiSelect     =   -1  'True
      ShowWeekNumbers =   -1  'True
      StartOfWeek     =   297861121
      TrailingForeColor=   -2147483647
      CurrentDate     =   43936
      MinDate         =   2
   End
End
Attribute VB_Name = "frmCalendarioAnual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
