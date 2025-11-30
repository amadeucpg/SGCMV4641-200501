VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmF3 
   Caption         =   "F3"
   ClientHeight    =   5400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10485
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   5400
   ScaleWidth      =   10485
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnLocalizar 
      Height          =   375
      Left            =   4170
      Picture         =   "F3.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Pesquisa código"
      Top             =   4890
      Width           =   375
   End
   Begin VB.TextBox edProcura 
      Height          =   285
      Left            =   2655
      TabIndex        =   10
      Top             =   4905
      Width           =   1515
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   405
      Left            =   6030
      Top             =   4890
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   714
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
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
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "F3.frx":0172
      Height          =   4215
      Left            =   90
      TabIndex        =   9
      Top             =   465
      Width           =   10185
      _ExtentX        =   17965
      _ExtentY        =   7435
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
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
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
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
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   """R$ ""#.##0,00"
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
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Left            =   8685
      TabIndex        =   8
      Text            =   "2"
      Top             =   195
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.CheckBox chkAjustar 
      Caption         =   "Ajustar?"
      Height          =   270
      Left            =   9345
      TabIndex        =   7
      Top             =   195
      Visible         =   0   'False
      Width           =   930
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   7995
      TabIndex        =   6
      Text            =   "1"
      Top             =   195
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.CommandButton btnSair 
      Height          =   375
      Left            =   4920
      Picture         =   "F3.frx":0187
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Cancela"
      Top             =   4890
      Width           =   375
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   7305
      TabIndex        =   4
      Text            =   "0"
      Top             =   195
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.CommandButton btnOk 
      Height          =   375
      Left            =   4545
      Picture         =   "F3.frx":0289
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Sai salvando"
      Top             =   4890
      Width           =   375
   End
   Begin VB.CommandButton btnProcurarTudo 
      Height          =   375
      Left            =   5295
      Picture         =   "F3.frx":038B
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Filtra"
      Top             =   4890
      Width           =   375
   End
   Begin VB.Label Label1 
      Caption         =   "Posicionar em:"
      Height          =   255
      Left            =   1560
      TabIndex        =   11
      Top             =   4830
      Width           =   1065
   End
   Begin VB.Label lblOperacao 
      Caption         =   "Operação atual: Selecionar"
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
      Left            =   3180
      TabIndex        =   3
      Top             =   15
      Width           =   4200
   End
   Begin VB.Label lblTabela 
      Caption         =   "CEM -"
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
      Left            =   60
      TabIndex        =   2
      Top             =   15
      Width           =   2460
   End
End
Attribute VB_Name = "frmF3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnHelp_Click()

End Sub

Private Sub btnLocalizar_Click()
On Error GoTo Err_Sub
    If Me.edProcura.Text <> "" Then
        Adodc1.Recordset.Find Adodc1.Recordset.Fields(0).Name & "='" & edProcura.Text & "'", , , 1
        
        If Adodc1.Recordset.EOF Then
            Adodc1.Recordset.MoveLast
        End If
    End If
Exit_Sub:
    Exit Sub

Err_Sub:
    Resume Exit_Sub

End Sub

Private Sub btnOk_Click()
    Unload Me
End Sub

Private Sub btnProcurarTudo_Click()
On Error GoTo Err_Sub
    Dim cString As String
    cString = UCase(Me.Adodc1.RecordSource)
    
    If InStr(cString, "SELECT") = 0 Then
        cTabela = Me.Adodc1.RecordSource
    Else
        cString = Mid(cString, InStr(cString, "FROM ") + 5)
        cTabela = Mid(cString, 1, InStr(cString, " ") - 1)
    End If
    
    Set oObjeto = Me.Adodc1
    
    frmFiltro.Show vbModal, Me

Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub btnSair_Click()
    lOk = False
    Unload Me
End Sub

Private Sub DataGrid1_DblClick()
    btnOk_Click
End Sub

Private Sub edProcura_LostFocus()
    btnLocalizar_Click
End Sub

Private Sub Form_Activate()
On Error GoTo Err_Sub
    lOk = True
    
    If chkAjustar.Value = 1 Then
        If DataGrid1.Columns.Count = 1 Then
            DataGrid1.Columns(0).Width = Me.DataGrid1.Columns(0).Width * 5.5
        End If
        
        If DataGrid1.Columns.Count > 1 Then
            DataGrid1.Columns(1).Width = Me.DataGrid1.Columns(0).Width * 4.5
        End If
        
        If DataGrid1.Columns.Count > 2 Then
            DataGrid1.Columns(2).Width = Me.DataGrid1.Columns(0).Width * 3
        End If
    End If
    
    btnLocalizar_Click
    
    
Exit_Sub:
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
                Unload Me
    End Select
End Sub

Private Sub Form_Load()

    If booIsFom Then
        Adodc1.ConnectionString = strConnectFom
    Else
        Adodc1.ConnectionString = cStringConnect
    End If
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Err_Sub
    'Os valores de Text1, Text2 e Text3 podem ser alterados pela rotina que chamou o F3
    If Adodc1.Recordset.RecordCount = 0 Then
        cRetorno1 = ""
        cRetorno2 = ""
        cRetorno3 = ""
        cRetorno4 = ""
    Else
        cRetorno1 = DataGrid1.Columns(0).Text
        If Me.DataGrid1.Columns.Count > 1 Then
            cRetorno2 = DataGrid1.Columns(1).Text
        End If
        If Me.DataGrid1.Columns.Count > 2 Then
            cRetorno3 = DataGrid1.Columns(2).Text
        End If
        'Caso haja necessidade de retorno de + de 4 valores, o ideal é montar um recordset
        'no form que a chamou utilizando a cRetorno1
        If Me.DataGrid1.Columns.Count > 3 Then
            cRetorno4 = DataGrid1.Columns(3).Text
        End If
    End If
Exit_Sub:
    Exit Sub
Err_Sub:
    MsgBox "Foi encontrado um erro inesperado" & Chr(13) & Chr(10) & Err.Description
    Resume Exit_Sub
End Sub
