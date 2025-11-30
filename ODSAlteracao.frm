VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmODSAlt 
   Caption         =   "Alteração de datas da ODS"
   ClientHeight    =   5700
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9615
   ControlBox      =   0   'False
   LinkTopic       =   "Form2"
   ScaleHeight     =   5700
   ScaleWidth      =   9615
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtTurma 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   4560
      Locked          =   -1  'True
      TabIndex        =   16
      Tag             =   "invisivel"
      Text            =   "campo"
      Top             =   930
      Width           =   4380
   End
   Begin VB.CommandButton btnSair 
      Height          =   495
      Left            =   4920
      Picture         =   "ODSAlteracao.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Sai"
      Top             =   5085
      Width           =   495
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   2295
      Left            =   120
      TabIndex        =   13
      Top             =   2640
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   4048
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   1
      RowHeight       =   15
      FormatLocked    =   -1  'True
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
      ColumnCount     =   8
      BeginProperty Column00 
         DataField       =   "ID"
         Caption         =   "ID"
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
         DataField       =   "DATA"
         Caption         =   "DATA"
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
         DataField       =   "ODS"
         Caption         =   "ODS"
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
         DataField       =   "CAMPO"
         Caption         =   "CAMPO"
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
         DataField       =   "DE"
         Caption         =   "DE"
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
         DataField       =   "PARA"
         Caption         =   "PARA"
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
         DataField       =   "MOTIVO"
         Caption         =   "MOTIVO"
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
      BeginProperty Column07 
         DataField       =   "RESPONSAVEL"
         Caption         =   "RESPONSAVEL"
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
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            Object.Visible         =   0   'False
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   4305,26
         EndProperty
         BeginProperty Column07 
            ColumnWidth     =   1739,906
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtPara 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   7455
      Locked          =   -1  'True
      TabIndex        =   10
      Tag             =   "invisivel"
      Text            =   "para"
      Top             =   600
      Width           =   1740
   End
   Begin VB.TextBox txtDe 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   4815
      Locked          =   -1  'True
      TabIndex        =   9
      Tag             =   "invisivel"
      Text            =   "de"
      Top             =   600
      Width           =   1740
   End
   Begin VB.TextBox txtCampo 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   1080
      Locked          =   -1  'True
      TabIndex        =   8
      Tag             =   "invisivel"
      Text            =   "campo"
      Top             =   600
      Width           =   2580
   End
   Begin VB.TextBox txtResponsavel 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   4920
      Locked          =   -1  'True
      TabIndex        =   7
      Text            =   "Responsável"
      Top             =   120
      Width           =   4665
   End
   Begin VB.TextBox txtData 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   2880
      Locked          =   -1  'True
      TabIndex        =   6
      Text            =   "data"
      Top             =   120
      Width           =   1260
   End
   Begin VB.TextBox edMotivo 
      Height          =   1095
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Tag             =   "invisivel"
      Top             =   1155
      Width           =   9435
   End
   Begin VB.CommandButton btnOk 
      Height          =   495
      Left            =   4305
      Picture         =   "ODSAlteracao.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   3
      Tag             =   "invisivel"
      ToolTipText     =   "Sai salvando"
      Top             =   5085
      Width           =   495
   End
   Begin VB.TextBox Cod 
      Appearance      =   0  'Flat
      BackColor       =   &H80000004&
      BorderStyle     =   0  'None
      DataField       =   "ODS"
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
      Left            =   1110
      TabIndex        =   0
      Text            =   "ODS"
      Top             =   90
      Width           =   1260
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   7320
      Top             =   5265
      Visible         =   0   'False
      Width           =   1935
      _ExtentX        =   3413
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   2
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
      Connect         =   "Provider=SQLOLEDB.1;Password=sgcs_cem;Persist Security Info=True;User ID=cem_eng_sgcs;Initial Catalog=CEM;Data Source=DBSQLPROD"
      OLEDBString     =   "Provider=SQLOLEDB.1;Password=sgcs_cem;Persist Security Info=True;User ID=cem_eng_sgcs;Initial Catalog=CEM;Data Source=DBSQLPROD"
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "ODS_Alt"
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
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Turma"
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
      Left            =   3840
      TabIndex        =   17
      Tag             =   "invisivel"
      Top             =   930
      Width           =   540
   End
   Begin VB.Label Label1 
      Caption         =   "Alterar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   2
      Left            =   120
      TabIndex        =   15
      Tag             =   "invisivel"
      Top             =   600
      Width           =   735
   End
   Begin VB.Label Label3 
      Caption         =   "Para:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   6720
      TabIndex        =   12
      Tag             =   "invisivel"
      Top             =   600
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "De:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   4200
      TabIndex        =   11
      Tag             =   "invisivel"
      Top             =   600
      Width           =   375
   End
   Begin VB.Label Label1 
      Caption         =   "Motivo atual p/ alteração"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Tag             =   "invisivel"
      Top             =   930
      Width           =   3150
   End
   Begin VB.Label Label1 
      Caption         =   "Alterações anteriores"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   2355
      Width           =   2310
   End
   Begin VB.Label Label25 
      Caption         =   "ODS nº: "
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
      Left            =   90
      TabIndex        =   2
      Top             =   90
      Width           =   1095
   End
End
Attribute VB_Name = "frmODSAlt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rst As ADODB.Recordset
Private Sub btnOk_Click()
'Tratamento de erros
On Error GoTo Errado
Dim rstAtualizaDatas As ADODB.Recordset
    If Me.edMotivo.Text = "" Then
        MsgBox "Por favor, digite o motivo da alteração nas datas da ODS"
        Me.edMotivo.SetFocus
    Else
        Set rstAtualizaDatas = New ADODB.Recordset
        With rstAtualizaDatas
            .Open "select * from ods_alt", cnn, adOpenKeyset, adLockOptimistic
            .AddNew
            !DATA = txtData
            !ODS = Cod
            !campo = txtCampo
            !de = txtDe
            !para = txtPara
            !Motivo = Trim(edMotivo)
            !responsavel = txtResponsavel
            !Turma = txtTurma
            .Update
            .Close
        End With
        Set rstAtualizaDatas = Nothing
        Unload Me
    End If


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnSair_Click()
'Tratamento de erros
On Error GoTo Errado

    If Not btnOk.Visible Then
        Unload Me
    Else
        If MsgBox("Deseja realmente sair sem salvar a alteração?", vbYesNo) = vbYes Then
        
            Select Case txtCampo
            Case Is = "Previsão de término"
                frmOdsVisual.PFECH = strPFecha
            End Select
            
            Unload Me
            
        End If
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Load()
'Tratamento de erros
On Error GoTo Errado
    
    Set rst = New ADODB.Recordset
    
    With rst
        .Open "select * from ods_alt where ods=" & frmOdsVisual.Adodc1.Recordset!ODS & " order by id", cnn, adOpenStatic, adLockReadOnly
    End With

    Set DataGrid1.DataSource = rst
    Set Me.Cod.DataSource = rst

    Screen.MousePointer = vbDefault
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'Tratamento de erros
On Error GoTo Errado

    rst.Close
    Set rst = Nothing


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

