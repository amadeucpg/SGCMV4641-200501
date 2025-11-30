VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmPessoalCHorasVisual 
   Caption         =   "Complemento de Horas"
   ClientHeight    =   6420
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7575
   LinkTopic       =   "Form2"
   ScaleHeight     =   6420
   ScaleWidth      =   7575
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox cmbTipo 
      Height          =   315
      ItemData        =   "PessoalCHorasVisual.frx":0000
      Left            =   885
      List            =   "PessoalCHorasVisual.frx":000A
      TabIndex        =   34
      Text            =   "Acrescentar horas"
      Top             =   510
      Width           =   2865
   End
   Begin VB.Frame Frame1 
      Caption         =   "Acréscimo"
      Height          =   1260
      Left            =   240
      TabIndex        =   23
      Top             =   3750
      Width           =   6855
      Begin VB.TextBox Horasa 
         Height          =   285
         Left            =   1905
         Locked          =   -1  'True
         TabIndex        =   27
         Top             =   270
         Width           =   1500
      End
      Begin VB.TextBox Minsa 
         Height          =   285
         Left            =   4110
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   270
         Width           =   1515
      End
      Begin VB.TextBox Horaca 
         DataField       =   "ALMOÇOF"
         Height          =   285
         Left            =   1905
         Locked          =   -1  'True
         TabIndex        =   25
         Top             =   750
         Width           =   1530
      End
      Begin VB.TextBox Minca 
         Height          =   285
         Left            =   4125
         Locked          =   -1  'True
         TabIndex        =   24
         Top             =   690
         Width           =   1515
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Total horas s/Acréscimo"
         Height          =   195
         Index           =   7
         Left            =   150
         TabIndex        =   33
         Top             =   285
         Width           =   1725
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "hora(s)"
         Height          =   195
         Index           =   8
         Left            =   3615
         TabIndex        =   32
         Top             =   285
         Width           =   480
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "Total horas c/Acréscimo"
         Height          =   195
         Index           =   9
         Left            =   135
         TabIndex        =   31
         Top             =   795
         Width           =   1740
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "hora(s)"
         Height          =   195
         Index           =   10
         Left            =   3615
         TabIndex        =   30
         Top             =   735
         Width           =   480
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "minutos(s)"
         Height          =   195
         Index           =   13
         Left            =   5790
         TabIndex        =   29
         Top             =   285
         Width           =   705
      End
      Begin VB.Label lblFieldLabel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         Caption         =   "minutos(s)"
         Height          =   195
         Index           =   0
         Left            =   5805
         TabIndex        =   28
         Top             =   735
         Width           =   705
      End
   End
   Begin MSMask.MaskEdBox FIM 
      Height          =   315
      Left            =   2445
      TabIndex        =   22
      Top             =   2280
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   5
      Mask            =   "##:##"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox INICIO 
      Height          =   315
      Left            =   885
      TabIndex        =   21
      Top             =   2280
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   556
      _Version        =   393216
      MaxLength       =   5
      Mask            =   "##:##"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton btnF3Data 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F3"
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
      Left            =   2370
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Chama tabela"
      Top             =   1485
      Width           =   375
   End
   Begin VB.Frame opcHoraAlmoco 
      Caption         =   "Fez horário de almoço ou de jantar?"
      Height          =   765
      Left            =   240
      TabIndex        =   17
      Top             =   2820
      Width           =   3375
      Begin VB.OptionButton Option2 
         Caption         =   "Não"
         Height          =   210
         Left            =   1950
         TabIndex        =   19
         Top             =   300
         Value           =   -1  'True
         Width           =   1185
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Sim"
         Height          =   255
         Left            =   165
         TabIndex        =   18
         Top             =   300
         Width           =   930
      End
   End
   Begin VB.CommandButton btnGravarcomAcrescimo 
      Caption         =   "Somar c/acrescimo"
      Height          =   390
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Sai salvando"
      Top             =   5865
      Width           =   1380
   End
   Begin VB.CommandButton btnGravarSemAcrescimo 
      Caption         =   "Somar s/acrescimo"
      Height          =   390
      Left            =   2325
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Sai salvando"
      Top             =   5865
      Width           =   1380
   End
   Begin VB.CommandButton btnSair 
      Height          =   390
      Left            =   5100
      Picture         =   "PessoalCHorasVisual.frx":0030
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Cancela"
      Top             =   5865
      Width           =   375
   End
   Begin VB.CommandButton btnHelp 
      Height          =   390
      Left            =   5490
      Picture         =   "PessoalCHorasVisual.frx":0132
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Ajuda"
      Top             =   5865
      Width           =   375
   End
   Begin VB.CommandButton btnF3Registro 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F3"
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
      Left            =   1740
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Chama tabela"
      Top             =   975
      Width           =   375
   End
   Begin VB.TextBox DiaSemana 
      Height          =   285
      Left            =   4125
      TabIndex        =   9
      Top             =   1500
      Width           =   2775
   End
   Begin VB.TextBox DATA 
      Height          =   285
      Left            =   885
      TabIndex        =   7
      Top             =   1485
      Width           =   1485
   End
   Begin VB.TextBox NOME 
      DataField       =   "NOME"
      DataSource      =   "Adodc1"
      Height          =   285
      Left            =   2175
      TabIndex        =   5
      Top             =   960
      Width           =   4695
   End
   Begin VB.TextBox Registro 
      DataField       =   "REGISTRO"
      DataSource      =   "Adodc1"
      Height          =   285
      Left            =   885
      Locked          =   -1  'True
      TabIndex        =   4
      Top             =   975
      Width           =   855
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   3000
      Top             =   5400
      Visible         =   0   'False
      Width           =   1830
      _ExtentX        =   3228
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
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "Pedido"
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
      Left            =   120
      TabIndex        =   0
      Text            =   "Registro"
      Top             =   5880
      Width           =   1695
   End
   Begin VB.Label lblTipo 
      Caption         =   "Tipo"
      Height          =   225
      Left            =   210
      TabIndex        =   35
      Top             =   555
      Width           =   660
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Fim"
      Height          =   195
      Index           =   6
      Left            =   2175
      TabIndex        =   11
      Top             =   2310
      Width           =   240
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Início"
      Height          =   195
      Index           =   5
      Left            =   210
      TabIndex        =   10
      Top             =   2295
      Width           =   405
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Dia da semana"
      Height          =   195
      Index           =   4
      Left            =   3030
      TabIndex        =   8
      Top             =   1545
      Width           =   1065
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Data"
      Height          =   195
      Index           =   3
      Left            =   210
      TabIndex        =   6
      Top             =   1530
      Width           =   345
   End
   Begin VB.Label lblFieldLabel 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Registro"
      Height          =   195
      Index           =   1
      Left            =   210
      TabIndex        =   3
      Top             =   1020
      Width           =   585
   End
   Begin VB.Label Label25 
      Caption         =   "CEM - Registro: "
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
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   2460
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
      Left            =   2760
      TabIndex        =   1
      Top             =   0
      Width           =   4335
   End
End
Attribute VB_Name = "frmPessoalCHorasVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim nOpcao As Integer

'Private Sub btnF3Data_Click()
'    If DATA.Text <> "" Then
'        Calendar1.Value = DATA.Text
'    End If
'
'    Set oObjeto = DATA
'
'    Calendar1.Visible = True
'    Calendar1.SetFocus
'End Sub

Private Sub btnF3Registro_Click()
    frmF3.lblTabela.Caption = "CEM - Pessoal"
    frmF3.chkAjustar = 1
    If Not IsNull(Adodc1.Recordset.Fields("REGISTRO").Value) Then
        frmF3.edProcura.Text = Adodc1.Recordset.Fields("REGISTRO").Value
    End If
    frmF3.Adodc1.RecordSource = "SELECT REGISTRO, NOME, CARGO FROM PESSOAL WHERE [SAÍDA] IS NULL ORDER BY SIGLA"
    frmF3.Adodc1.Refresh
    
    frmF3.Show vbModal, Me
    If lOk Then
        Adodc1.RecordSource = "Select * From PessoalCHoras WHERE REGISTRO=" & cRetorno1
        Adodc1.Refresh
        
        If Adodc1.Recordset.RecordCount < 1 Then
            Adodc1.Recordset.AddNew
            Adodc1.Recordset.Fields("REGISTRO").Value = cRetorno1
            Adodc1.Recordset.Fields("NOME").Value = cRetorno2
            Adodc1.Recordset.Update
        End If
    End If
End Sub

Private Sub btnSair_Click()
    Unload Me
End Sub

'Private Sub Calendar1_DblClick()
'    oObjeto.Text = Calendar1.Value
'    oObjeto.SetFocus
'    Calendar1_LostFocus
'End Sub

'Private Sub Calendar1_LostFocus()
'    'Tentei mudar o DataField do calendário, mas não resolveu, por isso essas linhas...
'    'Os eventos no VB são deploráveis, nem o visible = false no calendário funcionou...
'    oObjeto.Text = Calendar1.Value
'    Calendar1.Visible = False
'    oObjeto.SetFocus
'End Sub

Private Sub cmbTipo_LostFocus()
    btnGravarcomAcrescimo.Visible = (cmbTipo.ListIndex = 0)
    Frame1.Visible = (cmbTipo.ListIndex = 0)
    
    If btnGravarcomAcrescimo.Visible Then
        btnGravarSemAcrescimo.Caption = "Somar s/ acréscimo"
    Else
        btnGravarSemAcrescimo.Caption = "Deduzir horas"
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
                Unload Me
    End Select
    
End Sub

Private Sub Form_Load()
    'Habilito ou não os cpos
    ControlaCampos Me
    
    Adodc1.ConnectionString = cStringConnect
    
    If IsLoaded("frmPessoalCHorasLista") Then
        Adodc1.RecordSource = frmPessoalCHorasLista.Adodc1.RecordSource
    Else
        Adodc1.RecordSource = "Select * From PessoalCHoras ORDER BY REGISTRO"
    End If
    
    Adodc1.Refresh
    
    lblOperacao.Caption = "Operação atual : " & cOperacao
        
    If cOperacao = "Incluir" Then
        Adodc1.Recordset.AddNew
    Else
        Adodc1.Recordset.AbsolutePosition = frmPessoalLista.Adodc1.Recordset.AbsolutePosition
    End If
    
    Adodc1.Enabled = (cOperacao = "Visualizar")
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

Private Sub btnGravarcomAcrescimo_Click()
On Error GoTo Err_btnGravarcomAcrescimo_Click

    Dim pergunta As String
    Dim sql As String
    Dim sql1 As New ADODB.Recordset
    Dim sql2 As New ADODB.Recordset
    Dim sql3 As String
    Dim sql4 As String
    Dim sql5 As New ADODB.Recordset
    Dim sdoatual As Integer
    Dim TOTAL As Integer
    Dim hs As Integer
    Dim ms As Integer
    Dim ht As Integer
    Dim mt As Integer
    Dim datanum As Integer
    Dim excedente As Variant
    
    If Me.Registro = "" Or Me.DATA = "" Or Me.INICIO = "" Or Me.FIM = "" Then
        MsgBox "Existem dados em branco. Por favor complete.", , "Alerta"
        Exit Sub
    End If
    If Me.FIM < Me.INICIO Then
        MsgBox "O final da jornada não pode ser menor que o inicio da jornada.", vbOKOnly, "Alerta"
        Exit Sub
    End If
    
    pergunta = MsgBox("Os dados serão gravados COM os acrescimos." & Chr(13) & "Confirma a gravação?", vbYesNo, "Pergunta")
    If pergunta = vbNo Then
        Exit Sub
    Else
        TOTAL = DateDiff("n", Me.INICIO, Me.FIM)
        
        sql1.Open "SELECT * FROM tbControle", cnn, adOpenKeyset, adLockOptimistic
        sql2.Open "SELECT * FROM PessoalCHoras WHERE REGISTRO=" & Me!Registro, cnn, adOpenKeyset, adLockOptimistic
        sql5.Open "SELECT * FROM tbAcresHora", cnn, adOpenKeyset, adLockOptimistic
        
        If nOpcao = 1 Then
            If (sql2!JORNADA = 0) Then
                TOTAL = TOTAL - 60
                Else
                TOTAL = TOTAL - 90
            End If
        End If
        datanum = Weekday(DATA)
        
        Select Case datanum
            Case Is = 1
                If sql2!JORNADA = 0 Then
                TOTAL = TOTAL + 480
                Else
                TOTAL = TOTAL + 450
                End If
            Case 2 To 6
                If TOTAL > 120 Then
                excedente = TOTAL - 120
                TOTAL = (excedente * 1.55) + 180
                Else
                TOTAL = TOTAL * 1.5
                End If
            Case Is = 7
                If TOTAL > 600 Then
                excedente = TOTAL - 600
                TOTAL = (excedente * 1.55) + 900
                Else
                TOTAL = TOTAL * 1.5
                End If
        End Select
        
        sdoatual = (0 & sql2!SALDOHORAS) + TOTAL
        hs = sdoatual \ 60
        ms = sdoatual Mod 60
        ht = TOTAL \ 60
        mt = TOTAL Mod 60
        
        sql2!SALDOHORAS = sdoatual
        sql2!HORAS = hs
        sql2!MINUTOS = ms
        sql2.Update
        
        With sql1
            .AddNew
            !Registro = Me!Registro
            !DATA = CDate(Me!DATA)
            !DiaSemana = Me!DiaSemana
            !INICIO = CDate(Me!INICIO)
            !FIM = CDate(Me!FIM)
            !TOTAL = TOTAL
            !HORAS = ht
            !MINUTOS = mt
            !Descrição = "Acrescimo"
            .Update
            
            .AddNew
            !Registro = Me!Registro
            !DATA = CDate(Me!DATA)
            !DiaSemana = Me!DiaSemana
            !TOTAL = sdoatual
            !HORAS = hs
            !MINUTOS = ms
            !Descrição = "Saldo"
            .Update
        End With
                
        sql5.AddNew
        With sql5
            !Registro = Me!Registro
            !DATA = CDate(Me!DATA)
            !INICIO = CDate(Me!INICIO)
            !FIM = CDate(Me!FIM)
            !TOTAL = TOTAL
            !HoraAlmo = nOpcao
        End With
        sql5.Update
    
        sql1.Close
        sql2.Close
        sql5.Close
        Set sql1 = Nothing
        Set sql2 = Nothing
        Set sql5 = Nothing
    End If
        
    MsgBox "Horas acrescentadas com exito" & Chr(13) & "O saldo atual é " & hs & " horas e " & ms & " minutos", , "Aviso"
    LimpaCampo

Exit_btnGravarcomAcrescimo_Click:
    Exit Sub

Err_btnGravarcomAcrescimo_Click:
    MsgBox Err.Description
    Resume Exit_btnGravarcomAcrescimo_Click

End Sub

Private Sub DATA_Change()
On Error GoTo Err_Data_Change
    If DATA <> "" Then
        DiaSemana = WeekdayName(Weekday(DATA))
    Else
        diadasemana = ""
    End If
    
Exit_Data_Change:
    Exit Sub

Err_Data_Change:
    MsgBox Err.Description
    Resume Exit_Data_Change

End Sub
Private Sub Fim_LostFocus()
On Error GoTo Err_Fim_LostFocus
    
    If Me.INICIO = "" Or Me.FIM = "" Then Exit Sub
        
    Dim sql2 As New ADODB.Recordset
    Dim TOTAL As Integer
    Dim hs As Integer
    Dim ms As Integer
    Dim ht As Integer
    Dim mt As Integer
    Dim datanum As Integer
    Dim excedente As Variant

    TOTAL = DateDiff("n", Me.INICIO, Me.FIM)
    Set sql2 = New ADODB.Recordset
    sql2.Open "SELECT * FROM PessoalCHoras WHERE REGISTRO=" & Me!Registro, cnn, adOpenKeyset, adLockOptimistic
    
    If nOpcao = 1 Then
        If sql2!JORNADA = 0 Then
            TOTAL = TOTAL - 60
        Else
            TOTAL = TOTAL - 90
        End If
    End If
    Horasa = TOTAL \ 60
    Minsa = TOTAL Mod 60
    datanum = Weekday(DATA)
    
    Select Case datanum
        Case Is = 1
            If sql2!JORNADA = 0 Then
                TOTAL = TOTAL + 480
            Else
                TOTAL = TOTAL + 450
            End If
        Case 2 To 6
            If TOTAL > 120 Then
                excedente = TOTAL - 120
                TOTAL = (excedente * 1.55) + 180
            Else
                TOTAL = TOTAL * 1.5
            End If
        Case Is = 7
            If TOTAL > 600 Then
                excedente = TOTAL - 600
                TOTAL = (excedente * 1.55) + 900
            Else
                TOTAL = TOTAL * 1.5
            End If
    End Select
    hs = sdoatual \ 60
    ms = sdoatual Mod 60
    ht = TOTAL \ 60
    mt = TOTAL Mod 60
    
Horaca = ht
Minca = mt

Exit_Fim_LostFocus:
    Exit Sub

Err_Fim_LostFocus:
    MsgBox Err.Description
    Resume Exit_Fim_LostFocus

End Sub

Public Function LimpaCampo()
    Registro = ""
    NOME = ""
    DATA = ""
    nOpcao = 0
    Option1.Value = False
    Option2.Value = False
    
End Function

Private Sub btnFechar_Click()
On Error GoTo Err_btnFechar_Click
    DoCmd.Close
    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "ResumoHoras"
    DoCmd.OpenForm stDocName, , , stLinkCriteria
    
Exit_btnFechar_Click:
    Exit Sub

Err_btnFechar_Click:
    MsgBox Err.Description
    Resume Exit_btnFechar_Click
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Err_Form_Unload
Dim pergunta As String
If Me.Registro = "" Or Me.DATA = "" Then
Else
    pergunta = MsgBox("Existem dados não gravados. Deseja gravar?", vbYesNo, "Pergunta")
    If pergunta = vbYes Then
        btnGravarcomAcrescimo_Click
    End If
End If

Exit_Form_Unload:
    Exit Sub

Err_Form_Unload:
    MsgBox Err.Description
    Resume Exit_Form_Unload

End Sub

Private Sub btnGravarSemAcrescimo_Click()
    On Error GoTo Err_btnGravarSemAcrescimo_Click
    Dim pergunta As String
    Dim sql As String
    Dim sql1 As New ADODB.Recordset
    Dim sql2 As New ADODB.Recordset
    Dim sql3 As String
    Dim sql4 As String
    Dim sql5 As New ADODB.Recordset
    Dim sdoatual As Integer
    Dim TOTAL As Integer
    Dim hs As Integer
    Dim ms As Integer
    Dim ht As Integer
    Dim mt As Integer
    Dim excedente As Variant
    
    If Me.Registro = "" Or Me.DATA = "" Or Me.INICIO = "" Or Me.FIM = "" Then
        MsgBox "Existem dados em branco. Por favor complete.", , "Alerta"
        Exit Sub
    End If
    
    If Me.FIM < Me.INICIO Then
        MsgBox "O final da jornada não pode ser menor que o inicio da jornada.", vbOKOnly, "Alerta"
        Exit Sub
    End If
    
    'pergunta = MsgBox("Os dados serão gravados SEM os acrescimos." & Chr(13) & "Confirma a gravação?", vbYesNo, "Pergunta")
    
    'If pergunta = vbNo Then
    '    Exit Sub
    'Else
        TOTAL = DateDiff("n", Me.INICIO, Me.FIM)
        
        sql1.Open "SELECT * FROM tbControle", cnn, adOpenKeyset, adLockOptimistic
        sql2.Open "SELECT * FROM PessoalCHoras WHERE REGISTRO=" & Me!Registro, cnn, adOpenKeyset, adLockOptimistic
        sql5.Open "SELECT * FROM tbAcresHora", cnn, adOpenKeyset, adLockOptimistic
                
        If nOpcao = 1 Then
            If (sql2!JORNADA = 0) Then
                TOTAL = TOTAL - 60
            Else
                TOTAL = TOTAL - 90
            End If
        End If
        
        If btnGravarcomAcrescimo.Visible Then
            sdoatual = (0 & sql2!SALDOHORAS) + TOTAL
        Else
            sdoatual = (0 & sql2!SALDOHORAS) - TOTAL
        End If
        
        hs = sdoatual \ 60
        ms = sdoatual Mod 60
        ht = TOTAL \ 60
        mt = TOTAL Mod 60
        
        sql2!SALDOHORAS = sdoatual
        sql2!HORAS = hs
        sql2!MINUTOS = ms
        sql2.Update
        
        With sql1
            .AddNew
            !Registro = Me!Registro
            !DATA = CDate(Me!DATA)
            !DiaSemana = Me!DiaSemana
            !INICIO = CDate(Me!INICIO)
            !FIM = CDate(Me!FIM)
            !TOTAL = TOTAL
            !HORAS = ht
            !MINUTOS = mt
            !Descrição = "Acrescimo"
        
            !Registro = Me!Registro
            !DATA = CDate(Me!DATA)
            !DiaSemana = Me!DiaSemana
            !TOTAL = sdoatual
            !HORAS = hs
            !MINUTOS = ms
            !Descrição = "Saldo"
            .Update
        End With
        
        With sql5
            .AddNew
            !Registro = Me!Registro
            !DATA = CDate(Me!DATA)
            !INICIO = Me!INICIO
            !FIM = Me!FIM
            !TOTAL = TOTAL
            !HoraAlmo = nOpcao
            .Update
        End With
        
        sql1.Close
        sql2.Close
        sql5.Close
        Set sql1 = Nothing
        Set sql2 = Nothing
        Set sql5 = Nothing
    'End If
    
    MsgBox "Horas calculadas com êxito" & Chr(13) & "O saldo atual é " & hs & " horas e " & ms & " minutos", , "Aviso"
    
    LimpaCampo
    
Exit_btnGravarSemAcrescimo_Click:
    Exit Sub

Err_btnGravarSemAcrescimo_Click:
    MsgBox Err.Description
    Resume Exit_btnGravarSemAcrescimo_Click
    
End Sub

Private Sub opcHoraAlmoco_Click()
    On Error GoTo Err_opcHoraAlmoco_Click

    Dim sql2 As ADODB.Recordset
    Dim TOTAL As Integer
    Dim hs As Integer
    Dim ms As Integer
    Dim ht As Integer
    Dim mt As Integer
    Dim datanum As Integer
    Dim excedente As Variant
    
 If Me!INICIO = "" Or Me!FIM = "" Then Exit Sub

        TOTAL = DateDiff("n", Me.INICIO, Me.FIM)
        Set sql2 = New ADODB.Recordset
        sql2.Open "SELECT * FROM PessoalCHoras WHERE REGISTRO=" & Me!Registro, cnn, adOpenKeyset, adLockOptimistic


    If opcHoraAlmoco = 1 Then
        If sql2!JORNADA = 0 Then
            TOTAL = TOTAL - 60
        Else
            TOTAL = TOTAL - 90
        End If
    End If
    Horasa = TOTAL \ 60
    Minsa = TOTAL Mod 60
    datanum = Weekday(DATA)
    
    Select Case datanum
        Case Is = 1
            If sql2!JORNADA = 0 Then
            TOTAL = TOTAL + 480
            Else
            TOTAL = TOTAL + 450
            End If
        Case 2 To 6
            If TOTAL > 120 Then
            excedente = TOTAL - 120
            TOTAL = (excedente * 1.55) + 180
            Else
            TOTAL = TOTAL * 1.5
            End If
        Case Is = 7
            If TOTAL > 600 Then
            excedente = TOTAL - 600
            TOTAL = (excedente * 1.55) + 900
            Else
            TOTAL = TOTAL * 1.5
            End If
    End Select
    hs = sdoatual \ 60
    ms = sdoatual Mod 60
    ht = TOTAL \ 60
    mt = TOTAL Mod 60
    
Horaca = ht
Minca = mt

Exit_opcHoraAlmoco_Click:
    Exit Sub

Err_opcHoraAlmoco_Click:
    MsgBox Err.Description
    Resume Exit_opcHoraAlmoco_Click

End Sub

Private Sub Option1_Click()
    nOpcao = 1
End Sub

Private Sub Option2_Click()
    nOpcao = 2
End Sub
