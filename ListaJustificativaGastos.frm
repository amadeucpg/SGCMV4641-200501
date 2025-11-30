VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmListaJustificativaGastos 
   Caption         =   "Justificativas de Gastos com Fundo Rotativo de Caixa"
   ClientHeight    =   6540
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12960
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6540
   ScaleWidth      =   12960
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Filtros"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   120
      TabIndex        =   10
      Top             =   5280
      Width           =   4215
      Begin VB.CommandButton btnLimparFiltro 
         Caption         =   "Limpar filtros"
         Height          =   375
         Left            =   3000
         TabIndex        =   14
         Top             =   720
         Width           =   1095
      End
      Begin VB.CommandButton btnAplicarFiltro 
         Caption         =   "Aplicar filtros"
         Height          =   375
         Left            =   3000
         TabIndex        =   13
         Top             =   240
         Width           =   1095
      End
      Begin VB.ComboBox cmbPesqOds 
         Height          =   315
         Left            =   720
         TabIndex        =   11
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label lblOds 
         Caption         =   "ODS"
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
         Left            =   120
         TabIndex        =   12
         Top             =   240
         Width           =   495
      End
   End
   Begin VB.CommandButton btnSair 
      Height          =   615
      Left            =   7875
      Picture         =   "ListaJustificativaGastos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Sai"
      Top             =   5880
      Width           =   615
   End
   Begin VB.CommandButton btnPrimeiroReg 
      Height          =   615
      Left            =   5415
      Picture         =   "ListaJustificativaGastos.frx":0102
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Primeiro registro"
      Top             =   5880
      Width           =   615
   End
   Begin VB.CommandButton btnVoltaReg 
      Height          =   615
      Left            =   6030
      Picture         =   "ListaJustificativaGastos.frx":0204
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Volta um registro"
      Top             =   5880
      Width           =   615
   End
   Begin VB.CommandButton btnAvancaReg 
      Height          =   615
      Left            =   6645
      Picture         =   "ListaJustificativaGastos.frx":0376
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Avança um registro"
      Top             =   5880
      Width           =   615
   End
   Begin VB.CommandButton btnUltimoReg 
      Height          =   615
      Left            =   7260
      Picture         =   "ListaJustificativaGastos.frx":04E8
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Último registro"
      Top             =   5880
      Width           =   615
   End
   Begin VB.CommandButton btnIncluir 
      Caption         =   "Incluir "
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
      Height          =   435
      Left            =   7860
      TabIndex        =   4
      Top             =   5280
      Width           =   1455
   End
   Begin VB.CommandButton btnExcluir 
      Caption         =   "Excluir"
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
      Height          =   435
      Left            =   9315
      TabIndex        =   3
      Top             =   5280
      Width           =   1455
   End
   Begin VB.CommandButton btnAlterar 
      Caption         =   "Alterar"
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
      Height          =   435
      Left            =   6405
      TabIndex        =   2
      Top             =   5280
      Width           =   1455
   End
   Begin VB.CommandButton btnVisualizar 
      Caption         =   "Visualizar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   4470
      TabIndex        =   1
      Top             =   5280
      Width           =   1935
   End
   Begin MSDataGridLib.DataGrid dtgJustificativas 
      Height          =   5175
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   9128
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
      ColumnCount     =   14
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
         DataField       =   "ReciboAdiantamento"
         Caption         =   "Recibo"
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
         DataField       =   "Data"
         Caption         =   "Data"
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
         DataField       =   "TipoDocumento"
         Caption         =   "Tipo"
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
         DataField       =   "Ods"
         Caption         =   "Ods"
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
         DataField       =   "Fornecedor"
         Caption         =   "Fornecedor/Funcionário"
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
         DataField       =   "NumeroNF"
         Caption         =   "Nota Fiscal"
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
         DataField       =   "Valor"
         Caption         =   "Valor"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   2
         EndProperty
      EndProperty
      BeginProperty Column08 
         DataField       =   "Descrição"
         Caption         =   "Descrição"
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
      BeginProperty Column09 
         DataField       =   "Justificativa"
         Caption         =   "Justificativa"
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
      BeginProperty Column10 
         DataField       =   "Observações"
         Caption         =   "Observações"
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
      BeginProperty Column11 
         DataField       =   "RegistroComprador"
         Caption         =   "Reg.Comprador"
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
      BeginProperty Column12 
         DataField       =   "NomeComprador"
         Caption         =   "Nome do Comprador"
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
      BeginProperty Column13 
         DataField       =   "Aprovado"
         Caption         =   "Aprovado"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   5
            Format          =   ""
            HaveTrueFalseNull=   1
            TrueValue       =   "Sim"
            FalseValue      =   "Não"
            NullValue       =   ""
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   7
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column01 
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column02 
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column03 
            Object.Visible         =   0   'False
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column04 
            ColumnWidth     =   705,26
         EndProperty
         BeginProperty Column05 
            ColumnWidth     =   3495,118
         EndProperty
         BeginProperty Column06 
            ColumnWidth     =   915,024
         EndProperty
         BeginProperty Column07 
            Alignment       =   1
            ColumnWidth     =   1200,189
         EndProperty
         BeginProperty Column08 
            Object.Visible         =   -1  'True
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column09 
            Object.Visible         =   -1  'True
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column10 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column11 
            Alignment       =   1
            ColumnWidth     =   1200,189
         EndProperty
         BeginProperty Column12 
            Object.Visible         =   0   'False
            ColumnWidth     =   1739,906
         EndProperty
         BeginProperty Column13 
            Alignment       =   2
            Object.Visible         =   0   'False
            ColumnWidth     =   764,787
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmListaJustificativaGastos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAlterar_Click()
On Error GoTo Errado

    If rstJustificativas!Aprovado Then
        MsgBox "Esta justificativa não pode ser alterada." & vbCrLf & _
                "Ela já foi aprovada.", , "Fundo Fixo"
        btnVisualizar_Click
        Exit Sub
    Else
    
        strOperacao = "Alterar"
        
        Select Case TipoGasto
        Case Is = "Nota Fiscal"
            frmJustificativaGastos.Caption = frmJustificativaGastos.Caption & "  -  " & strOperacao
            frmJustificativaGastos.Show vbModal, Me
        Case Is = "Diárias"
            frmJustificativaDiarias.Caption = frmJustificativaDiarias.Caption & "  -  " & strOperacao
            frmJustificativaDiarias.Show vbModal, Me
        Case Is = "BVP"
            frmJustificativaBVP.Caption = frmJustificativaBVP.Caption & "  -  " & strOperacao
            frmJustificativaBVP.Show vbModal, Me
        End Select

    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub btnAplicarFiltro_Click()
On Error GoTo Errado

If cmbPesqOds = "Todos" Or cmbPesqOds = "" Then
    MsgBox "Não existe um numero para filtrar."
    Exit Sub
End If

    Select Case TipoGasto
    Case Is = "Nota Fiscal"
        If rstJustificativas.State = adStateOpen Then rstJustificativas.Close
        rstJustificativas.Open "Select * from gastosfr where ods=" & cmbPesqOds & " and tipodocumento='Nota Fiscal' order by id", cnn, adOpenKeyset, adLockOptimistic
    Case Is = "Diárias"
        If rstJustificativas.State = adStateOpen Then rstJustificativas.Close
        rstJustificativas.Open "Select * from gastosfr where ods=" & cmbPesqOds & " and tipodocumento='Diárias' order by id", cnn, adOpenKeyset, adLockOptimistic
        
    Case Is = "BVP"
        If rstJustificativas.State = adStateOpen Then rstJustificativas.Close
        rstJustificativas.Open "Select * from gastosfr where ods=" & cmbPesqOds & " and tipodocumento='BVP' order by id", cnn, adOpenKeyset, adLockOptimistic
    End Select

    Set dtgJustificativas.DataSource = rstJustificativas
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnexcluir_Click()
On Error GoTo Errado

    If rstJustificativas!Aprovado Then
        MsgBox "Esta justificativa não pode ser excluída." & vbCrLf & "Ela já foi aprovada.", , "Fundo Fixo"
        Exit Sub
    Else
        If MsgBox("Tem certeza que deseja excluir esta justificativa?", vbYesNo, "Fundo Fixo") = vbYes Then
            rstJustificativas.Delete adAffectCurrent
        Else
            Exit Sub
        End If
    End If

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub btnIncluir_Click()
On Error GoTo Errado

    strOperacao = "Incluir"
    
    Select Case TipoGasto
        Case Is = "Nota Fiscal"
            frmJustificativaGastos.Caption = frmJustificativaGastos.Caption & "  -  " & strOperacao
            rstJustificativas.AddNew
            rstJustificativas!DATA = Date
            rstJustificativas!Aprovado = False
            rstJustificativas!TipoDocumento = "Nota fiscal"
            frmJustificativaGastos.Show vbModal, Me
        Case Is = "Diárias"
            frmJustificativaDiarias.Caption = frmJustificativaDiarias.Caption & "  -  " & strOperacao
            rstJustificativas.AddNew
            rstJustificativas!DATA = Date
            rstJustificativas!Aprovado = False
            rstJustificativas!TipoDocumento = "Diárias"
            frmJustificativaDiarias.Show vbModal, Me
        Case Is = "BVP"
            frmJustificativaBVP.Caption = frmJustificativaBVP.Caption & "  -  " & strOperacao
            rstJustificativas.AddNew
            rstJustificativas!DATA = Date
            rstJustificativas!Aprovado = False
            rstJustificativas!TipoDocumento = "BVP"
            frmJustificativaBVP.Show vbModal, Me
    End Select
    
            rstJustificativas.Requery
            rstJustificativas.MoveLast

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnLimparFiltro_Click()
On Error GoTo Errado

cmbPesqOds = "Todos"

    Select Case TipoGasto
    Case Is = "Nota Fiscal"
        If rstJustificativas.State = adStateOpen Then rstJustificativas.Close
        rstJustificativas.Open "Select * from gastosfr where tipodocumento='Nota Fiscal' order by id", cnn, adOpenKeyset, adLockOptimistic
    Case Is = "Diárias"
        If rstJustificativas.State = adStateOpen Then rstJustificativas.Close
        rstJustificativas.Open "Select * from gastosfr where tipodocumento='Diárias' order by id", cnn, adOpenKeyset, adLockOptimistic
        
    Case Is = "BVP"
        If rstJustificativas.State = adStateOpen Then rstJustificativas.Close
        rstJustificativas.Open "Select * from gastosfr where tipodocumento='BVP' order by id", cnn, adOpenKeyset, adLockOptimistic
    End Select

    Set dtgJustificativas.DataSource = rstJustificativas
    
    rstJustificativas.MoveLast
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnVisualizar_Click()
On Error GoTo Errado
    
    strOperacao = "Visualizar"
        
        Select Case TipoGasto
        Case Is = "Nota Fiscal"
            frmJustificativaGastos.Caption = frmJustificativaGastos.Caption & "  -  " & strOperacao
            frmJustificativaGastos.Show vbModal, Me
        Case Is = "Diárias"
            frmJustificativaDiarias.Caption = frmJustificativaDiarias.Caption & "  -  " & strOperacao
            frmJustificativaDiarias.Show vbModal, Me
        Case Is = "BVP"
            frmJustificativaBVP.Caption = frmJustificativaBVP.Caption & "  -  " & strOperacao
            frmJustificativaBVP.Show vbModal, Me
        End Select

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Command1_Click()
End Sub

Private Sub Form_Load()
On Error GoTo Errado
Dim rst As New ADODB.Recordset


    rstJustificativas.CursorLocation = adUseClient
    
    Select Case TipoGasto
    Case Is = "Nota Fiscal"
        rstJustificativas.Open "Select * from gastosfr where tipodocumento='Nota Fiscal' order by id", cnn, adOpenKeyset, adLockOptimistic
        rst.Open "Select distinct ods from gastosfr where tipodocumento='Nota Fiscal' order by ods", cnn, adOpenStatic, adLockReadOnly
    Case Is = "Diárias"
        rstJustificativas.Open "Select * from gastosfr where tipodocumento='Diárias' order by id", cnn, adOpenKeyset, adLockOptimistic
        rst.Open "Select distinct ods from gastosfr where tipodocumento='Diárias' order by ods", cnn, adOpenStatic, adLockReadOnly
        dtgJustificativas.Columns(6).Caption = "Registro"
        dtgJustificativas.Columns(11).Visible = False
        
    Case Is = "BVP"
        rstJustificativas.Open "Select * from gastosfr where tipodocumento='BVP' order by id", cnn, adOpenKeyset, adLockOptimistic
        rst.Open "Select distinct ods from gastosfr where tipodocumento='BVP' order by ods", cnn, adOpenStatic, adLockReadOnly
        dtgJustificativas.Columns(6).Visible = False
        dtgJustificativas.Columns(11).Visible = False
    End Select

    Me.Caption = Me.Caption & " - " & TipoGasto
    Set dtgJustificativas.DataSource = rstJustificativas
    
    If Not rstJustificativas.EOF Then rstJustificativas.MoveLast
    
'carrega combo ODS
    
        cmbPesqOds.Clear
    
    Do While Not rst.EOF
        cmbPesqOds.AddItem rst!ODS
        rst.MoveNext
    Loop
        cmbPesqOds.AddItem "Todos"
        cmbPesqOds.Text = "Todos"
    rst.Close
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    rstJustificativas.Close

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

Private Sub btnVoltaReg_Click()
On Error GoTo Errado
    rstJustificativas.MovePrevious

    If rstJustificativas.BOF Then
        rstJustificativas.MoveFirst
        btnPrimeiroReg.Enabled = False
        btnVoltaReg.Enabled = False
    End If
    
    btnAvancaReg.Enabled = True
    btnUltimoReg.Enabled = True
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnAvancaReg_Click()
On Error GoTo Errado
    rstJustificativas.MoveNext

    If rstJustificativas.EOF Then
        rstJustificativas.MoveLast
        btnUltimoReg.Enabled = False
        btnAvancaReg.Enabled = False
    End If
    
    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True
 
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub btnUltimoReg_Click()
On Error GoTo Errado

    rstJustificativas.MoveLast
        
    btnAvancaReg.Enabled = False
    btnVoltaReg.Enabled = True
    btnPrimeiroReg.Enabled = True
    btnUltimoReg.Enabled = False
    
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Private Sub btnPrimeiroReg_Click()
On Error GoTo Errado

    rstJustificativas.MoveFirst
    
    btnAvancaReg.Enabled = True
    btnVoltaReg.Enabled = False
    btnUltimoReg.Enabled = True
    btnPrimeiroReg.Enabled = False
   
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

