VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmFechamentos 
   Caption         =   "Fechamentos"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5070
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   5070
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnFechar 
      Caption         =   "Fechar"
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
      Left            =   3750
      TabIndex        =   11
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton btnCancelar 
      Caption         =   "Cancelar"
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
      Left            =   2535
      TabIndex        =   6
      Top             =   2760
      Width           =   1215
   End
   Begin VB.CommandButton btnOk 
      Caption         =   "Confirmar"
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
      Left            =   1320
      TabIndex        =   5
      Top             =   2760
      Width           =   1215
   End
   Begin VB.TextBox txtAprovadoPor 
      DataField       =   "AprovadoPor"
      Height          =   285
      Left            =   1920
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   2160
      Width           =   3015
   End
   Begin VB.CheckBox chkAprovado 
      Caption         =   "Aprovado"
      DataField       =   "Aprovado"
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
      Height          =   255
      Left            =   1920
      TabIndex        =   3
      Top             =   1680
      Width           =   1335
   End
   Begin VB.ComboBox cmbTipoFechamento 
      DataField       =   "Fechamento"
      Height          =   315
      ItemData        =   "Fechamentos.frx":0000
      Left            =   1920
      List            =   "Fechamentos.frx":000A
      TabIndex        =   2
      Top             =   1200
      Width           =   1335
   End
   Begin VB.TextBox txtValor 
      DataField       =   "ValorDisponivel"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """R$ ""#.##0,00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1046
         SubFormatType   =   2
      EndProperty
      Height          =   285
      Left            =   1920
      TabIndex        =   1
      Top             =   720
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker dtpData 
      DataField       =   "Data"
      Height          =   375
      Left            =   1920
      TabIndex        =   0
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   61341697
      CurrentDate     =   39773
   End
   Begin VB.Label Label4 
      Caption         =   "Aprovado por"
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
      TabIndex        =   10
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "Tipo fechamento"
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
      TabIndex        =   9
      Top             =   1200
      Width           =   1575
   End
   Begin VB.Label Label2 
      Caption         =   "Valor"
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
      TabIndex        =   8
      Top             =   720
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Data"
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
      TabIndex        =   7
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "frmFechamentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCancelar_Click()
On Error GoTo Errado

    If MsgBox("Deseja realmente sair sem salvar as alterações?", vbYesNo, "Fundo Fixo") = vbNo Then
        Exit Sub
    Else
        rstFechamentos.CancelBatch adAffectCurrent
        Unload Me
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnFechar_Click()
On Error GoTo Errado

    If MsgBox("Deseja salvar as alterações?", vbYesNo, "Fundo Fixo") = vbNo Then
        rstFechamentos.CancelBatch adAffectCurrent
        Unload Me
    Else
        rstFechamentos.UpdateBatch adAffectCurrent
        Unload Me
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnOk_Click()
On Error GoTo Errado
Dim rst As New ADODB.Recordset

    'verifica se a data já existe.
    If strOperacao = "Incluir" Then
        rst.Open "select data from valordisponivel where data='" & TrataData(dtpData) & "'", cnn, adOpenStatic, adLockReadOnly
            If rst.RecordCount <> 0 Then
                MsgBox "Esta data já existe. Não pode haver dois fechamentos no mesmo dia.", , "Fundo Fixo"
                Exit Sub
            End If
        rst.Close
    End If
    
    rstFechamentos.UpdateBatch adAffectCurrent
    Unload Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim objObjeto As Object
    
    For Each objObjeto In Me.Controls
    
        If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is DTPicker Or _
            TypeOf objObjeto Is ComboBox Then
            Set objObjeto.DataSource = rstFechamentos
        End If
        
    Next

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Function TrataData(dtData As Date)

        TrataData = Month(dtData) & "/" & Day(dtData) & "/" & Year(dtData)

End Function

