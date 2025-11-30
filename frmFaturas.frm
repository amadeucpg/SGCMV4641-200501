VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmFaturas 
   Caption         =   "Lancamentos"
   ClientHeight    =   4470
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   8985
   Icon            =   "frmFaturas.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   4470
   ScaleWidth      =   8985
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox Combo1 
      DataField       =   "TipoPagamento"
      DataSource      =   "Adodc1"
      Height          =   315
      ItemData        =   "frmFaturas.frx":1CCA
      Left            =   6840
      List            =   "frmFaturas.frx":1CD4
      TabIndex        =   37
      Top             =   120
      Width           =   1935
   End
   Begin VB.CommandButton btnOk 
      Height          =   615
      Left            =   3480
      Picture         =   "frmFaturas.frx":1CED
      Style           =   1  'Graphical
      TabIndex        =   36
      ToolTipText     =   "Sai salvando"
      Top             =   3720
      Width           =   615
   End
   Begin VB.CommandButton btnSair 
      Height          =   615
      Left            =   4095
      Picture         =   "frmFaturas.frx":1DEF
      Style           =   1  'Graphical
      TabIndex        =   35
      ToolTipText     =   "Cancela"
      Top             =   3720
      Width           =   615
   End
   Begin MSDataListLib.DataCombo DataCombo2 
      Bindings        =   "frmFaturas.frx":1EF1
      DataField       =   "Recebedor"
      DataSource      =   "Adodc1"
      Height          =   315
      Left            =   1200
      TabIndex        =   33
      Tag             =   "requerido"
      ToolTipText     =   "Recebedor"
      Top             =   3240
      Width           =   3375
      _ExtentX        =   5953
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "NOME"
      Text            =   ""
      Object.DataMember      =   "cmdGestor"
   End
   Begin VB.TextBox Text5 
      DataField       =   "NumeroPrid"
      DataSource      =   "Adodc1"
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
      Left            =   1080
      TabIndex        =   29
      Top             =   3720
      Width           =   1095
   End
   Begin VB.TextBox Text4 
      DataField       =   "OBSERVACOES"
      DataSource      =   "Adodc1"
      Height          =   855
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   28
      Top             =   2280
      Width           =   8775
   End
   Begin VB.TextBox Text3 
      DataField       =   "MedicaoEventos"
      DataSource      =   "Adodc1"
      Height          =   300
      Left            =   6960
      TabIndex        =   25
      Top             =   1440
      Width           =   1815
   End
   Begin VB.TextBox Text2 
      DataField       =   "VALOR_FATURA"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """R$"" #.##0,00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1046
         SubFormatType   =   2
      EndProperty
      DataSource      =   "Adodc1"
      Height          =   300
      Left            =   5280
      TabIndex        =   23
      Tag             =   "requerido"
      ToolTipText     =   "Valor"
      Top             =   1440
      Width           =   1455
   End
   Begin VB.TextBox Text1 
      DataField       =   "NUM_FATURA"
      DataSource      =   "Adodc1"
      Height          =   300
      Left            =   3960
      TabIndex        =   21
      Tag             =   "requerido"
      ToolTipText     =   "Numero"
      Top             =   1440
      Width           =   1095
   End
   Begin VB.ComboBox cboEncerramento 
      DataField       =   "Encerramento"
      DataSource      =   "Adodc1"
      Height          =   315
      ItemData        =   "frmFaturas.frx":1F0A
      Left            =   120
      List            =   "frmFaturas.frx":1F14
      TabIndex        =   20
      Top             =   1440
      Width           =   1335
   End
   Begin MSDataListLib.DataCombo cboTipoDocumento 
      Bindings        =   "frmFaturas.frx":1F22
      DataField       =   "TipoDocumento"
      DataSource      =   "Adodc1"
      Height          =   315
      Left            =   1680
      TabIndex        =   18
      Tag             =   "requerido"
      ToolTipText     =   "Tipo do Documento"
      Top             =   1440
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "TipoDocumento"
      Text            =   ""
      Object.DataMember      =   "cmdTipoDocumento"
   End
   Begin VB.TextBox txtDataVencimento 
      DataField       =   "Vencimento"
      DataSource      =   "Adodc1"
      Height          =   300
      Left            =   6600
      TabIndex        =   15
      Top             =   720
      Width           =   1095
   End
   Begin VB.TextBox txtPrazoPagamento 
      DataField       =   "PrazoPagamento"
      DataSource      =   "Adodc1"
      Height          =   300
      Left            =   4320
      TabIndex        =   13
      Top             =   720
      Width           =   1095
   End
   Begin VB.TextBox txtDataRecebimento 
      DataField       =   "DataRecebimento"
      DataSource      =   "Adodc1"
      Height          =   300
      Left            =   2040
      TabIndex        =   11
      Tag             =   "requerido"
      ToolTipText     =   "Data de Recebimento"
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton btnCalendario 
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
      Height          =   300
      Index           =   3
      Left            =   7680
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Chama tabela"
      Top             =   720
      Width           =   375
   End
   Begin VB.CommandButton btnCalendario 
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
      Height          =   300
      Index           =   2
      Left            =   5400
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Chama tabela"
      Top             =   720
      Width           =   375
   End
   Begin VB.CommandButton btnCalendario 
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
      Height          =   300
      Index           =   1
      Left            =   3135
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Chama tabela"
      Top             =   720
      Width           =   375
   End
   Begin VB.CommandButton btnCalendario 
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
      Height          =   300
      Index           =   0
      Left            =   1200
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Chama tabela"
      Top             =   720
      Width           =   375
   End
   Begin VB.TextBox txtDataFatura 
      DataField       =   "DATA_FATURA"
      DataSource      =   "Adodc1"
      Height          =   300
      Left            =   120
      TabIndex        =   5
      Tag             =   "requerido"
      ToolTipText     =   "Data do Documento"
      Top             =   720
      Width           =   1095
   End
   Begin MSComCtl2.MonthView Calendario1 
      Height          =   2370
      Left            =   6000
      TabIndex        =   4
      Top             =   2760
      Visible         =   0   'False
      Width           =   2490
      _ExtentX        =   4392
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   53215233
      CurrentDate     =   41624
   End
   Begin VB.TextBox txtOds 
      DataSource      =   "Adodc1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   3600
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   0
      Width           =   975
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   7440
      Top             =   1800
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
   Begin VB.TextBox txtProcesso 
      DataSource      =   "Adodc1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1560
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   0
      Width           =   975
   End
   Begin MSDataListLib.DataCombo DataCombo1 
      Bindings        =   "frmFaturas.frx":1F3B
      DataField       =   "Gerente"
      DataSource      =   "Adodc1"
      Height          =   315
      Left            =   5640
      TabIndex        =   31
      Tag             =   "requerido"
      ToolTipText     =   "Gerente"
      Top             =   3240
      Width           =   3255
      _ExtentX        =   5741
      _ExtentY        =   556
      _Version        =   393216
      ListField       =   "NOME"
      Text            =   ""
      Object.DataMember      =   "cmdGerente"
   End
   Begin VB.Label Label16 
      Caption         =   "Tipo do Pagamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4920
      TabIndex        =   38
      Top             =   120
      Width           =   1815
   End
   Begin VB.Label Label15 
      Caption         =   "Recebedor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   120
      TabIndex        =   34
      Top             =   3240
      Width           =   1095
   End
   Begin VB.Label Label14 
      Caption         =   "Gerente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4800
      TabIndex        =   32
      Top             =   3240
      Width           =   735
   End
   Begin VB.Label Label13 
      Caption         =   "Nº PRID"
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
      Left            =   120
      TabIndex        =   30
      Top             =   3840
      Width           =   855
   End
   Begin VB.Label Label12 
      Caption         =   "Observações"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   120
      TabIndex        =   27
      Top             =   1920
      Width           =   1335
   End
   Begin VB.Label Label11 
      Caption         =   "Nº Medição/Eventos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   6960
      TabIndex        =   26
      Top             =   1200
      Width           =   1935
   End
   Begin VB.Label Label10 
      Caption         =   "Valor"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5280
      TabIndex        =   24
      Top             =   1200
      Width           =   855
   End
   Begin VB.Label Label9 
      Caption         =   "Número"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3960
      TabIndex        =   22
      Top             =   1200
      Width           =   855
   End
   Begin VB.Label Label8 
      Caption         =   "Encerramento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   120
      TabIndex        =   19
      Top             =   1200
      Width           =   1335
   End
   Begin VB.Label Label7 
      Caption         =   "Tipo do Documento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   1680
      TabIndex        =   17
      Top             =   1200
      Width           =   1815
   End
   Begin VB.Label Label6 
      Caption         =   "Data do Vencimento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   6600
      TabIndex        =   16
      Top             =   480
      Width           =   1935
   End
   Begin VB.Label Label5 
      Caption         =   "Prazo para pagamento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   4320
      TabIndex        =   14
      Top             =   480
      Width           =   2175
   End
   Begin VB.Label Label4 
      Caption         =   "Data do Recebimento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2040
      TabIndex        =   12
      Top             =   480
      Width           =   2055
   End
   Begin VB.Label Label3 
      Caption         =   "Data do Documento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   120
      TabIndex        =   6
      Top             =   480
      Width           =   1815
   End
   Begin VB.Label Label2 
      Caption         =   "ODS nº"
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
      Left            =   2640
      TabIndex        =   2
      Top             =   120
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Processo nº"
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
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "frmFaturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnCalendario_Click(Index As Integer)
On Error GoTo Errado

    Select Case Index
        Case Is = 0
            Set oObjeto = txtDataFatura
        Case Is = 1
            Set oObjeto = txtDataRecebimento
        Case Is = 2
            Set oObjeto = txtPrazoPagamento
        Case Is = 3
            Set oObjeto = txtDataVencimento
    End Select

    If oObjeto.Text <> "" Then
        Calendario1.Value = oObjeto.Text
    Else
        Calendario1.Value = Date
    End If


    Calendario1.Left = oObjeto.Left
    Calendario1.Top = oObjeto.Top + oObjeto.Height

    Calendario1.Visible = Not Calendario1.Visible

    If Calendario1.Visible Then Calendario1.SetFocus


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnOk_Click()
On Error GoTo Errado

    Dim ctl As Control
    Dim lPassou As Boolean
    Dim cCampos As String
    
    lPassou = True

    For Each ctl In Me.Controls
        With ctl
            If .Tag = "requerido" Then
                'Se ele tiver um Tag, não pode ser nulo e nem 0 (cpos numéricos)
                If (IsNull(ctl) Or (ctl = "") Or (ctl = 0)) Then
                    lPassou = False
                    ctl.BackColor = 8454143     'Amarelo
                    If ctl.ToolTipText <> "" Then
                        cCampos = ctl.ToolTipText & ", " & cCampos
                    Else
                        cCampos = ctl.Name & ", " & cCampos
                    End If
                Else
                    ctl.BackColor = 16777215    'Branco
                End If
            End If
        End With
    Next ctl
    
    If lPassou = False Then
        MsgBox "Os campos " & cCampos & " são obrigatórios."
        Exit Sub
    End If
    
    Adodc1.Recordset.Update
    MsgBox "Lançamento atualizado com sucesso."
    frmContratosVisual.AdodcFaturas.Refresh
    Unload Me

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

Private Sub Calendario1_DateClick(ByVal DateClicked As Date)
On Error GoTo Err_Sub

    oObjeto.Text = Calendario1.Value
    oObjeto.SetFocus
    
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub

End Sub

Private Sub Calendario1_LostFocus()
On Error GoTo Err_Sub

    Calendario1.Visible = False

Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub

End Sub

Private Sub Form_Load()
On Error GoTo Errado

    Calendario1.ZOrder
    
    txtProcesso.Text = frmContratosVisual.Adodc1.Recordset("PROCESSO")
    txtOds.Text = frmContratosVisual.Adodc1.Recordset("ODS")
    
    Adodc1.ConnectionString = cStringConnect
    
    If Not frmContratosVisual.AdodcFaturas.Recordset.EOF Then
        Adodc1.RecordSource = "Select * from FATURAS where id=" & frmContratosVisual.AdodcFaturas.Recordset("id")
    Else
        Adodc1.RecordSource = "Select * from FATURAS where id=1"
    End If
    
    Adodc1.Refresh
    
    If strOperacaContratos = "Incluir" Then
        Adodc1.Recordset.AddNew
        Adodc1.Recordset("PROCESSO") = frmContratosVisual.Adodc1.Recordset("PROCESSO")
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
