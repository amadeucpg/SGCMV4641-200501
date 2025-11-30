VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmReciboAdiantamento 
   Caption         =   "Recibo de adiantamento - Fundo Fixo"
   ClientHeight    =   2925
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6405
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   2925
   ScaleWidth      =   6405
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnImprimirRecibo 
      Caption         =   "Imprimir recibo"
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
      Left            =   480
      TabIndex        =   13
      Top             =   2400
      Width           =   1935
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
      Left            =   2415
      TabIndex        =   12
      Top             =   2400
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
      Left            =   3630
      TabIndex        =   11
      Top             =   2400
      Width           =   1215
   End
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
      Left            =   4845
      TabIndex        =   10
      Top             =   2400
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc adodcResponsavel 
      Height          =   330
      Left            =   4440
      Top             =   1680
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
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
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "ReciboAdiantamento.frx":0000
      DataField       =   "Responsavel"
      Height          =   315
      Left            =   2280
      TabIndex        =   9
      Top             =   1320
      Width           =   4095
      _ExtentX        =   7223
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Nome"
      Text            =   ""
   End
   Begin VB.ComboBox Combo2 
      DataField       =   "Motivo"
      Height          =   315
      ItemData        =   "ReciboAdiantamento.frx":001F
      Left            =   2280
      List            =   "ReciboAdiantamento.frx":002C
      TabIndex        =   8
      Top             =   960
      Width           =   3375
   End
   Begin VB.ComboBox Combo1 
      DataField       =   "area"
      Height          =   315
      ItemData        =   "ReciboAdiantamento.frx":0057
      Left            =   2280
      List            =   "ReciboAdiantamento.frx":0070
      TabIndex        =   7
      Top             =   570
      Width           =   1575
   End
   Begin MSComCtl2.DTPicker dtpData 
      DataField       =   "Data"
      Height          =   285
      Left            =   2280
      TabIndex        =   6
      Tag             =   "Data"
      Top             =   180
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   503
      _Version        =   393216
      Format          =   61472769
      CurrentDate     =   39776
   End
   Begin VB.TextBox txtValor 
      DataField       =   "Valor"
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
      Left            =   2280
      TabIndex        =   5
      Top             =   1710
      Width           =   1320
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Valor:"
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
      Index           =   5
      Left            =   150
      TabIndex        =   4
      Top             =   1755
      Width           =   510
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Responsavel:"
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
      Index           =   4
      Left            =   150
      TabIndex        =   3
      Top             =   1365
      Width           =   1170
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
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
      Height          =   195
      Index           =   3
      Left            =   150
      TabIndex        =   2
      Top             =   990
      Width           =   645
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Area:"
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
      Index           =   2
      Left            =   150
      TabIndex        =   1
      Top             =   615
      Width           =   465
   End
   Begin VB.Label lblFieldLabel 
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
      Index           =   1
      Left            =   150
      TabIndex        =   0
      Top             =   225
      Width           =   480
   End
End
Attribute VB_Name = "frmReciboAdiantamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
On Error GoTo Errado
Dim objObjeto As Object

    For Each objObjeto In Me.Controls
    
        If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is DTPicker Or _
            TypeOf objObjeto Is ComboBox Or TypeOf objObjeto Is DataCombo Then
            Set objObjeto.DataSource = rstReciboAdiantamento
        End If
        
    Next
    
    adodcResponsavel.ConnectionString = cStringConnect
    adodcResponsavel.RecordSource = "select nome from pessoal where registro>100 and registro<2000 order by nome"
    adodcResponsavel.Refresh

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnCancelar_Click()
On Error GoTo Errado

    If MsgBox("Deseja realmente sair sem salvar as alterações?", vbYesNo, "Fundo Fixo") = vbNo Then
        Exit Sub
    Else
        rstReciboAdiantamento.CancelBatch adAffectCurrent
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
        rstReciboAdiantamento.CancelBatch adAffectCurrent
        Unload Me
    Else
        rstReciboAdiantamento.UpdateBatch adAffectCurrent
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
    
    rstReciboAdiantamento.UpdateBatch adAffectCurrent
    Unload Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnImprimirRecibo_Click()
On Error GoTo Errado

    btnFechar_Click

    rsRelat.Open "select * from RecidoAdiantamentoFR where id=" & rstReciboAdiantamento!id, cnn, adOpenStatic, adLockReadOnly
    Set rptReciboAdiantamento.DataSource = rsRelat
    rptReciboAdiantamento.Show vbModal, Me
    rsRelat.Close
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

