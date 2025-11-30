VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmJustificativaGastos 
   Caption         =   "Justificativa de Gastos Fundo Rotativo"
   ClientHeight    =   7125
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6705
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   7125
   ScaleWidth      =   6705
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Combo1 
      DataField       =   "Tipodocumento"
      Height          =   315
      ItemData        =   "JustificativaGastos.frx":0000
      Left            =   2760
      List            =   "JustificativaGastos.frx":000D
      TabIndex        =   27
      Tag             =   "Tipo do documento"
      Top             =   915
      Width           =   1560
   End
   Begin VB.TextBox txtDescrição 
      DataField       =   "Descrição"
      Height          =   885
      Left            =   2775
      MultiLine       =   -1  'True
      TabIndex        =   26
      Tag             =   "Descrição"
      Top             =   2820
      Width           =   3855
   End
   Begin VB.TextBox txtJustificativa 
      DataField       =   "Justificativa"
      Height          =   885
      Left            =   2775
      MultiLine       =   -1  'True
      TabIndex        =   25
      Tag             =   "Justificativa"
      Top             =   3795
      Width           =   3855
   End
   Begin VB.TextBox txtObservações 
      DataField       =   "Observações"
      Height          =   885
      Left            =   2775
      MultiLine       =   -1  'True
      TabIndex        =   24
      Top             =   4770
      Width           =   3855
   End
   Begin VB.TextBox txtNomeComprador 
      DataField       =   "NomeComprador"
      Height          =   285
      Left            =   2775
      Locked          =   -1  'True
      TabIndex        =   23
      Tag             =   "Nome"
      Top             =   6135
      Width           =   3855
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
      Left            =   4965
      TabIndex        =   22
      Top             =   6600
      Width           =   1215
   End
   Begin MSDataListLib.DataCombo DataCombo2 
      Bindings        =   "JustificativaGastos.frx":002C
      DataField       =   "RegistroComprador"
      Height          =   315
      Left            =   2760
      TabIndex        =   21
      Tag             =   "Registro do comprador"
      Top             =   5760
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "Registro"
      Text            =   ""
   End
   Begin MSAdodcLib.Adodc adodcRegistro 
      Height          =   330
      Left            =   3960
      Top             =   5760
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
   Begin MSAdodcLib.Adodc adodcODS 
      Height          =   330
      Left            =   4560
      Top             =   840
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
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir Justificativa"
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
      Left            =   360
      TabIndex        =   19
      Top             =   6600
      Width           =   2175
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      DataField       =   "Data"
      Height          =   285
      Left            =   2760
      TabIndex        =   18
      Top             =   540
      Width           =   1320
      _ExtentX        =   2328
      _ExtentY        =   503
      _Version        =   393216
      Format          =   22872065
      CurrentDate     =   39773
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
      Left            =   2535
      TabIndex        =   17
      Top             =   6600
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
      Left            =   3750
      TabIndex        =   16
      Top             =   6600
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc adodcRecibo 
      Height          =   330
      Left            =   4080
      Top             =   120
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
   Begin MSDataListLib.DataCombo dtcNumeroRecibo 
      Bindings        =   "JustificativaGastos.frx":0048
      DataField       =   "ReciboAdiantamento"
      Height          =   315
      Left            =   2760
      TabIndex        =   1
      Tag             =   "Recibo de Adiantamento"
      Top             =   120
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "id"
      Text            =   ""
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
      Left            =   2775
      TabIndex        =   10
      Tag             =   "Valor"
      Top             =   2430
      Width           =   1320
   End
   Begin VB.TextBox txtNumeroNF 
      DataField       =   "NumeroNF"
      Height          =   285
      Left            =   2775
      TabIndex        =   8
      Top             =   2055
      Width           =   1020
   End
   Begin VB.TextBox txtFornecedor 
      DataField       =   "Fornecedor"
      Height          =   285
      Left            =   2775
      TabIndex        =   6
      Tag             =   "Fornecedor/Funcionario"
      Top             =   1680
      Width           =   3855
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "JustificativaGastos.frx":0062
      DataField       =   "ods"
      Height          =   315
      Left            =   2760
      TabIndex        =   20
      Tag             =   "ODS"
      Top             =   1290
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "ods"
      Text            =   ""
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Nome do Comprador:"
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
      Index           =   12
      Left            =   210
      TabIndex        =   15
      Top             =   6180
      Width           =   1785
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Registro do Comprador:"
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
      Index           =   11
      Left            =   210
      TabIndex        =   14
      Top             =   5805
      Width           =   2010
   End
   Begin VB.Label lblFieldLabel 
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
      Index           =   10
      Left            =   210
      TabIndex        =   13
      Top             =   4815
      Width           =   1185
   End
   Begin VB.Label lblFieldLabel 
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
      Index           =   9
      Left            =   210
      TabIndex        =   12
      Top             =   3840
      Width           =   1095
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Descrição:"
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
      Index           =   8
      Left            =   210
      TabIndex        =   11
      Top             =   2865
      Width           =   930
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
      Index           =   7
      Left            =   210
      TabIndex        =   9
      Top             =   2475
      Width           =   510
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Nota fiscal n°:"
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
      Index           =   6
      Left            =   210
      TabIndex        =   7
      Top             =   2100
      Width           =   1230
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Fornecedor/Funcionário:"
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
      Left            =   210
      TabIndex        =   5
      Top             =   1725
      Width           =   2115
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Ods:"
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
      Left            =   210
      TabIndex        =   4
      Top             =   1335
      Width           =   405
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Tipo do documento:"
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
      Left            =   210
      TabIndex        =   3
      Top             =   960
      Width           =   1710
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
      Index           =   2
      Left            =   210
      TabIndex        =   2
      Top             =   585
      Width           =   480
   End
   Begin VB.Label lblFieldLabel 
      AutoSize        =   -1  'True
      Caption         =   "Recibo de adiantamento n°:"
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
      Left            =   210
      TabIndex        =   0
      Top             =   195
      Width           =   2385
   End
End
Attribute VB_Name = "frmJustificativaGastos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCancelar_Click()
On Error GoTo Errado

    If MsgBox("Deseja realmente sair sem salvar as alterações?", vbYesNo, "Fundo Fixo") = vbNo Then
        Exit Sub
    Else
        rstJustificativas.CancelBatch adAffectCurrent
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

    If strOperacao <> "Visualizar" Then
        If MsgBox("Deseja salvar as alterações?", vbYesNo, "Fundo Fixo") = vbNo Then
            rstJustificativas.CancelBatch adAffectCurrent
            Unload Me
        Else
            If Not Requerido(Me) Then Exit Sub
            rstJustificativas.UpdateBatch adAffectCurrent
            Unload Me
        End If
    Else
        Unload Me
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnImprimir_Click()
On Error GoTo Errado
Dim intID As Integer

    intID = rstJustificativas!id
    
    If strOperacao = "Alterar" Then
        If MsgBox("Deseja salvar as alterações e imprimir a justificativa de gastos?", vbYesNo, "Fundo Fixo") = vbYes Then
            If Not Requerido(Me) Then Exit Sub
            
            rstJustificativas.UpdateBatch adAffectCurrent
        Else
            Exit Sub
        End If
    End If
    
    rsRelat.Open "select * from gastosfr where id=" & intID, cnn, adOpenStatic, adLockReadOnly
    Set rptJustificativaGastos.DataSource = rsRelat
        
    rptJustificativaGastos.Show vbModal
    
    rsRelat.Close

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnOk_Click()
On Error GoTo Errado

    If Not Requerido(Me) Then Exit Sub
    
    rstJustificativas.UpdateBatch adAffectCurrent
    Unload Me

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub DataCombo2_Click(Area As Integer)
On Error GoTo Errado
Dim rst As New ADODB.Recordset

    If DataCombo2 <> "" Then
        rst.Open "select nome from pessoal where registro=" & DataCombo2, cnn, adOpenStatic, adLockReadOnly
    
        If Not rst.EOF Then txtNomeComprador = rst!NOME
        
        rst.Close
    End If
   

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub DataCombo2_LostFocus()
On Error GoTo Errado
Dim rst As New ADODB.Recordset

    If DataCombo2 <> "" Then
        rst.Open "select nome from pessoal where registro=" & DataCombo2, cnn, adOpenStatic, adLockReadOnly
    
        If Not rst.EOF Then txtNomeComprador = rst!NOME
        
        rst.Close
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim objObjeto As Object

    Select Case strOperacao
        Case Is = "Visualizar"
            btnOk.Enabled = False
            btnCancelar.Enabled = False
            For Each objObjeto In Me.Controls
            
                If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is ComboBox Or _
                    TypeOf objObjeto Is DataCombo Then
                    objObjeto.Locked = True
                End If
                
                If TypeOf objObjeto Is DTPicker Then objObjeto.Enabled = False
                
            Next
        Case Is = "Incluir"
            btnImprimir.Enabled = False
            dtpData = Date
    End Select


    adodcRecibo.ConnectionString = cStringConnect
    adodcRecibo.RecordSource = "select * from RecidoAdiantamentoFR order by id"
    adodcRecibo.Refresh
    adodcODS.ConnectionString = cStringConnect
    adodcODS.RecordSource = "select ods from ods order by ods"
    adodcODS.Refresh
    adodcRegistro.ConnectionString = cStringConnect
    adodcRegistro.RecordSource = "select registro from pessoal where registro >100 and registro <2000 order by registro"
    adodcRegistro.Refresh
    
    
    For Each objObjeto In Me.Controls
    
        If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is DTPicker Or _
            TypeOf objObjeto Is ComboBox Or TypeOf objObjeto Is DataCombo Then
            Set objObjeto.DataSource = rstJustificativas
        End If
        
    Next

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
