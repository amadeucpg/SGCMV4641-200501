VERSION 5.00
Begin VB.Form frmAreaAcionada 
   Caption         =   "Areas"
   ClientHeight    =   4845
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3135
   Icon            =   "AreaAcionada.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4845
   ScaleWidth      =   3135
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   1620
      Picture         =   "AreaAcionada.frx":1CCA
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Cancela"
      Top             =   4200
      Width           =   495
   End
   Begin VB.CommandButton btnOk 
      Height          =   495
      Left            =   1020
      Picture         =   "AreaAcionada.frx":1DCC
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Sai salvando"
      Top             =   4200
      Width           =   495
   End
   Begin VB.ListBox List1 
      Appearance      =   0  'Flat
      Height          =   3735
      ItemData        =   "AreaAcionada.frx":1ECE
      Left            =   135
      List            =   "AreaAcionada.frx":1EE1
      TabIndex        =   0
      Top             =   120
      Width           =   2880
   End
End
Attribute VB_Name = "frmAreaAcionada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnOk_Click()

    strAlteraArea = Trim(List1.Text)
    
    Unload Me

End Sub

Private Sub btnSair_Click()

    Unload Me
    
End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim rst As New ADODB.Recordset

    strAlteraArea = ""
    
    rst.Open "select distinct turma from turmas order by turma", cnn, adOpenStatic, adLockReadOnly
    
    If Not rst.EOF Then
        rst.MoveFirst
        List1.Clear
        
        Do While Not rst.EOF
            List1.AddItem rst!Turma
            rst.MoveNext
        Loop
    
   End If
   
   rst.Close
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
