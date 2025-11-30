VERSION 5.00
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmIndices 
   Caption         =   "Indices"
   ClientHeight    =   8385
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   10305
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8385
   ScaleWidth      =   10305
   StartUpPosition =   2  'CenterScreen
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   8640
      Top             =   8160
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
      Connect         =   $"Indices.frx":0000
      OLEDBString     =   $"Indices.frx":00BC
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   "tempIndices"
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
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   255
      Left            =   8400
      TabIndex        =   7
      Top             =   7800
      Width           =   615
   End
   Begin VB.CommandButton btnGravarFechamento 
      Caption         =   "Gravar fechamento"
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
      TabIndex        =   6
      Top             =   7800
      Width           =   2175
   End
   Begin VB.CommandButton btnSair 
      Caption         =   "Sair"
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
      Left            =   6285
      TabIndex        =   5
      Top             =   7800
      Width           =   1455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Visualizar Impressão"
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
      Left            =   3765
      TabIndex        =   3
      Top             =   7800
      Width           =   2175
   End
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      Height          =   285
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   7680
      Width           =   1215
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Height          =   6855
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   12091
      _Version        =   393216
      AllowUpdate     =   0   'False
      HeadLines       =   4
      RowHeight       =   15
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   13
      BeginProperty Column00 
         DataField       =   "Mes"
         Caption         =   "Mes"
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
         DataField       =   "Ano"
         Caption         =   "Ano"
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
         DataField       =   "Setor"
         Caption         =   "Setor"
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
         DataField       =   "Turma"
         Caption         =   "Turma"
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
         DataField       =   "PrevInicial"
         Caption         =   "Previsão Inicial"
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
         DataField       =   "AbertasMes"
         Caption         =   "Abertas no Mes"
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
         DataField       =   "Prorrogado"
         Caption         =   "Prorro_ gado"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   "0,00%"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column07 
         DataField       =   "TotalPrevisto"
         Caption         =   "Total Previsto"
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
      BeginProperty Column08 
         DataField       =   "Indisponivel"
         Caption         =   "Indis_ ponivel"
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
         DataField       =   "PrevPossivel"
         Caption         =   "Previsão Possivel"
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
         DataField       =   "RealizadoQuant"
         Caption         =   "Realizado Quantidade"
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
         DataField       =   "RealizadoAntecipado"
         Caption         =   "Realizado Antecipado"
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
         DataField       =   "RealizadoPorcent"
         Caption         =   "Realizado Porcentagem"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "0,00%"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   5
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
            Object.Visible         =   0   'False
            ColumnWidth     =   464,882
         EndProperty
         BeginProperty Column01 
            Object.Visible         =   0   'False
            ColumnWidth     =   734,74
         EndProperty
         BeginProperty Column02 
            Object.Visible         =   0   'False
            ColumnWidth     =   2085,166
         EndProperty
         BeginProperty Column03 
            ColumnWidth     =   2085,166
         EndProperty
         BeginProperty Column04 
            Alignment       =   2
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column05 
            Alignment       =   2
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column06 
            Alignment       =   2
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column07 
            Alignment       =   2
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column08 
            Alignment       =   2
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column09 
            Alignment       =   2
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column10 
            Alignment       =   2
            ColumnWidth     =   1005,165
         EndProperty
         BeginProperty Column11 
            Alignment       =   2
            ColumnWidth     =   900,284
         EndProperty
         BeginProperty Column12 
            Alignment       =   1
            ColumnWidth     =   900,284
         EndProperty
      EndProperty
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Label1"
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
      Left            =   4560
      TabIndex        =   4
      Top             =   120
      Width           =   945
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Label1"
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
      TabIndex        =   1
      Top             =   120
      Width           =   825
   End
End
Attribute VB_Name = "frmIndices"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Tratamento de erros
'On Error GoTo Errado
'
'
'Exit_SemErro:
'    Exit Sub
'Errado:
'    MsgBox Err.Description
'    Resume Exit_SemErro
Dim CaminhoDestino As String

Private Sub btnGravarFechamento_Click()
On Error GoTo Errado
Dim rstVerifica As ADODB.Recordset

    If Not cPlanejamento Then
        MsgBox "Somente o pessoal do Planejamento pode gravar o fechamento de mês."
        Exit Sub
    Else
        Set rstVerifica = New ADODB.Recordset
        With rstVerifica
            .CursorLocation = adUseClient
            .Open "select * from tbindices where mes=" & intMes & " and ano=" & intAno & " and tipomanutencao='" & Trim(strTipoManutencao) & "'", conexao, adOpenStatic, adLockReadOnly
            If .RecordCount > 0 Then
                MsgBox "Já existe fechamento para o mês solicitado."
                Exit Sub
            End If
            .Close
            Set rstVerifica = Nothing
        End With
        If MsgBox("Deseja realmente gravar o fechamento das manutenções " & LCase(strTipoManutencao) & " para o mês de " & MonthName(intMes) & " de " & intAno, vbYesNo, "CEM") = vbYes Then
            GravarMes = True
            CalculaSetor
            GravarMes = False
            MsgBox "Gravação efetuada com sucesso."
            Unload Me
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

Private Sub btnSair_Click()
On Error GoTo Errado

    Unload Me


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Command1_Click()
On Error GoTo Errado

            'atribui o recordset shepe gerado ao datareport e define alguns dados ao rodapé do relatório
            Dim strSelectRel As String
            
            Dim strSQL As String
            
            strSelectRel = ""
            strSelectRel = "SELECT tempIndices.*, AreasCem.*, TurmaCem.* "
            strSelectRel = strSelectRel & "FROM (tempIndices LEFT JOIN TurmaCem ON tempIndices.Turma = TurmaCem.Turma) "
            strSelectRel = strSelectRel & "LEFT JOIN AreasCem ON tempIndices.Setor = AreasCem.AREA "
            strSelectRel = strSelectRel & "ORDER BY TurmaCem.Turma"
            
            strSQL = "SHAPE {" & strSelectRel & "} AS Command1 COMPUTE Command1 BY 'Setor', 'areascem.coordenador'"
            cnnShape.CursorLocation = adUseClient

            cnnShape.ConnectionString = "Provider=MSDataShape.1;Data Source=" & App.Path & "\Indices.mdb;Persist Security Info=False;Data Provider=Microsoft.Jet.OLEDB.4.0;"
            'abre a conexão com o banco de dados
            cnnShape.Open
            rstShape.Open strSQL, cnnShape, adOpenStatic, adLockReadOnly
                
            If rstShape.EOF = False Then
            
                Set rptIndices.DataSource = rstShape
                
                rptIndices.Sections("PageHeader").Controls("Label9").Caption = "Indices de manutenções " & Label2 & " do mês de " & UCase(MonthName(rstIndicesTemp!mes)) & " de " & rstIndicesTemp!ano
                
                rptIndices.Show vbModal, Me
                Me.MousePointer = 0
            Else
                MsgBox "Não existem dados a serem impressos", vbInformation, "Alerta"
                rstShape.Close
                cnnShape.Close
                Set rstShape = Nothing
                Set cnnShape = Nothing
            End If
            
            rstShape.Close
            cnnShape.Close
            Set rstShape = Nothing
            Set cnnShape = Nothing



Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub

Private Sub Command2_Click()
On Error GoTo Errado
Dim rstExcel As New ADODB.Recordset
    
    CaminhoDestino = "C:\Documents and Settings\" & sUserID & "\Meus documentos\CEM"
    
    If Not ArquivoExiste(CaminhoDestino) Then
        MkDir CaminhoDestino
    End If

On Error GoTo ErroArquivoOrigem
    Call FileCopy(App.Path & "\ModelosCem\AcompPrazos.xls", CaminhoDestino & "\AcompPrazos1.xls")

CriaPlanilha
    
Exit_SemErro:
    Unload Me
    Exit Sub
Errado:
        MsgBox Err.Description & " - Erro nº " & Err.Number
        Resume Exit_SemErro
ErroArquivoOrigem:
        MsgBox "Não é possivel executar a tarefa solicitada. Provavelmente a pasta " & vbCrLf & _
               "ModelosCem foi removida ou renomeada idevidamente. Entre em contato" & vbCrLf & _
               "com o administrador do sistema."
        Resume Exit_SemErro


End Sub

Private Sub Form_Load()
On Error GoTo Errado
    tempo1! = Timer

    GravarMes = False
    
    Set rstIndicesTemp = New ADODB.Recordset
    Set rstIndices = New ADODB.Recordset
    
    conexao.Execute "Delete * from tempindices"
    rstIndices.Open "select * from tbindices", conexao, adOpenKeyset, adLockOptimistic

    Label2 = strTipoManutencao

    With rstIndicesTemp
        .CursorLocation = adUseClient
        .Open "select * from tempindices order by setor, turma", conexao, adOpenKeyset, adLockOptimistic
        CalculaSetor
        .Requery
        Set DataGrid1.DataSource = rstIndicesTemp
        Label1.Caption = UCase(MonthName(rstIndicesTemp!mes)) & "/" & rstIndicesTemp!ano

    End With

    Text1 = Timer - tempo1
    

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo Errado

    Set DataGrid1.DataSource = Nothing
    If rstIndicesTemp.State = adStateOpen Then rstIndicesTemp.Close
    If rstIndices.State = adStateOpen Then rstIndices.Close
    Set rstIndices = Nothing
    Set rstIndicesTemp = Nothing


Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub
Function CalculaSetor()
Dim rst As ADODB.Recordset
Dim intPI As Integer
Dim intAlt As Integer
Dim intAPP As Integer
Dim intTP As Integer
Dim intIndisp As Integer
Dim intPP As Integer
Dim intRealizado As Integer
Dim intRealizadoAntecipado As Integer
Dim intRealPorc As Single
Dim strSelect As String
Dim strCondicao As String
Dim strSetor As String


Set rstSetor = New ADODB.Recordset

rstSetor.Open "AreasCem", conexao, adOpenStatic, adLockReadOnly

Do While Not rstSetor.EOF

    If Trim(rstSetor!SIGLA) <> "FLO" And Trim(rstSetor!SIGLA) <> "SGQ" Then
        strSetor = Trim(rstSetor!SIGLA)
        strSelect = ""
        strCondicao = ""
        
        If (strSetor <> "CEM") And (strSetor <> "ENG") Then CalculaTurma
        
        Set rst = New ADODB.Recordset
        
        strSelect = "Select count(ods) as numero from ods "
        strCondicao = "WHERE (DESTAQUE <> 1) AND (PEDS <> 'LM') AND (USERS LIKE '%" & strSetor & "%') AND " & strCondicaoManutencao
        
        '1º - calcula quant realizado
        strCondicao = strCondicao & "and (fecha >='" & strInicioPeriodo & "') and (fecha<='" & strFimPeriodo & "') "
        rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
        intRealizado = rst!Numero
        rst.Close
        
        '2º - calcula realizado antecipado
        strCondicao = strCondicao & "and (pfech > '" & strFimPeriodo & "')"
        rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
        intRealizadoAntecipado = rst!Numero
        rst.Close
        
        strCondicao = "WHERE (DESTAQUE <> 1) AND (PEDS <> 'LM') AND (USERS LIKE '%" & strSetor & "%') AND " & strCondicaoManutencao
        
        '1ºa - calcula realizado em periodos anteriores
        strCondicao = strCondicao & "AND (pfech >='" & strInicioPeriodo & "') and (pfech <='" & strFimPeriodo & "') "
        strCondicao = strCondicao & "and (fecha <'" & strInicioPeriodo & "')"
        rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
        intRealizado = intRealizado + rst!Numero
        rst.Close
        
        
        strCondicao = "WHERE (DESTAQUE <> 1) AND (PEDS <> 'LM') AND (USERS LIKE '%" & strSetor & "%') AND " & strCondicaoManutencao
        
        '4º - calcula abertas e com previsão para o proprio mes
        strCondicao = strCondicao & "AND (pfech>='" & strInicioPeriodo & "') and (pfech<='" & strFimPeriodo & "') "
        strCondicao = strCondicao & "and (pedd>='" & strInicioPeriodo & "')"
        rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
        intAPP = rst!Numero
        rst.Close
         strCondicao = "WHERE (DESTAQUE <> 1) AND (PEDS <> 'LM') AND (USERS LIKE '%" & strSetor & "%') AND " & strCondicaoManutencao
        
        '3º - calcula previsão inicial
        strCondicao = strCondicao & "AND (pfech >='" & strInicioPeriodo & "') and (pfech <='" & strFimPeriodo & "') "
        strCondicao = strCondicao & "and (pedd <'" & strInicioPeriodo & "')"
        rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
        intPI = rst!Numero
        rst.Close
       
        '5º - calcula alteradas prev.termino do mes para outro mes(prorrogadas)
        
        strSelect = "SELECT distinct Count(ODS_Alt.ODS) AS numero FROM ODS_Alt INNER JOIN ODS ON ODS_Alt.ODS = ODS.ODS "
        strCondicao = "Where (CAMPO = 'Previsão de término') and (DESTAQUE <> 1) "
        strCondicao = strCondicao & "and (de >='" & strInicioPeriodo & "') and (de <='" & strFimPeriodo & "') "
        strCondicao = strCondicao & "And (PARA >'" & strFimPeriodo & "') "
        strCondicao = strCondicao & "and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & "') "
        strCondicao = strCondicao & "And (Users Like '%" & strSetor & "%') and " & strCondicaoManutencao
        rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
        intAlt = rst!Numero
        rst.Close
    
        '6º - calcula previsão total
        intTP = intPI + intAPP + intAlt
        
        strCondicao = "WHERE (DESTAQUE <> 1) AND (PEDS <> 'LM') AND (USERS LIKE '%" & strSetor & "%') AND " & strCondicaoManutencao
        
        
        strSelect = "Select count(ods) as numero from ods "
        
        '7º - calcula indisponiveis
        strCondicao = strCondicao & "AND (pfech>='" & strInicioPeriodo & "') and (pfech<='" & strFimPeriodo & "') "
        strCondicao = strCondicao & "and indisponivel <> 0 "
        rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
        intIndisp = rst!Numero
        rst.Close
                
            'calcula alteradas prev.termino do mes para outro mes indisponiveis
        
        strSelect = "SELECT distinct Count(ODS_Alt.ODS) AS numero FROM ODS_Alt INNER JOIN ODS ON ODS_Alt.ODS = ODS.ODS "
        strCondicao = "Where (CAMPO = 'Previsão de término') and (DESTAQUE <> 1) "
        strCondicao = strCondicao & "and (de >='" & strInicioPeriodo & "') and (de <='" & strFimPeriodo & "') "
        strCondicao = strCondicao & "And (PARA >'" & strFimPeriodo & "') "
        strCondicao = strCondicao & "And (Users Like '%" & strSetor & "%') "
        strCondicao = strCondicao & "and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & "') "
        strCondicao = strCondicao & "and indisponivel <> 0 and " & strCondicaoManutencao
        rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
        intIndisp = intIndisp + rst!Numero
        rst.Close
        
        '8º - calcula previstos possiveis
        intPP = intTP - intIndisp
        
        'calcula porcentagem
        If intPP <> 0 Then intRealPorc = (intRealizado - intRealizadoAntecipado) / intPP Else intRealPorc = 0
        
        
        Set rst = Nothing
        
        If GravarMes Then
            'atualiza todos os indices na tabela
            With rstIndices
                .AddNew
                !tipomanutencao = Trim(strTipoManutencao)
                !mes = intMes
                !ano = intAno
                If Trim(rstSetor!SIGLA) = "CEM" Then
                    !setor = Trim(rstSetor!SIGLA)
                    !Turma = "Totais " & Trim(rstSetor!SIGLA)
                Else
                    !setor = Trim(rstSetor!area)
                    !Turma = "Totais " & Trim(rstSetor!area)
                End If
                !prorrogado = intAlt
                !previnicial = intPI
                !abertasmes = intAPP
                !totalprevisto = intTP
                !indisponivel = intIndisp
                !prevpossivel = intPP
                !realizadoquant = intRealizado
                !realizadoantecipado = intRealizadoAntecipado
                !realizadoporcent = intRealPorc
                .UpdateBatch adAffectCurrent
            End With
        Else
            'atualiza todos os indices na tabela temporária
            With rstIndicesTemp
                .AddNew
                !mes = intMes
                !ano = intAno
                If Trim(rstSetor!SIGLA) = "CEM" Then
                    !setor = Trim(rstSetor!SIGLA)
                    !Turma = "Totais " & Trim(rstSetor!SIGLA)
                Else
                    !setor = Trim(rstSetor!area)
                    !Turma = "Totais " & Trim(rstSetor!area)
                End If
                !prorrogado = intAlt
                !previnicial = intPI
                !abertasmes = intAPP
                !totalprevisto = intTP
                !indisponivel = intIndisp
                !prevpossivel = intPP
                !realizadoquant = intRealizado
                !realizadoantecipado = intRealizadoAntecipado
                !realizadoporcent = intRealPorc
                .UpdateBatch adAffectCurrent
            End With
        End If
    End If
    
    rstSetor.MoveNext
    
Loop

rstSetor.Close
Set rstSetor = Nothing

End Function

Function CalculaTurma()
Dim rst As ADODB.Recordset
Dim intPI As Integer
Dim intAPP As Integer
Dim intAlt As Integer
Dim intTP As Integer
Dim intIndisp As Integer
Dim intPP As Integer
Dim intRealizado As Integer
Dim intRealizadoAntecipado As Integer
Dim intRealPorc As Single
Dim strSelect As String
Dim strCondicao As String
Dim strCondicaoUsina As String
Dim strSetor As String
Dim strCondicaoComum As String

    strSetor = Trim(rstSetor!SIGLA)
    Set rstTurma = New ADODB.Recordset
    rstTurma.Open "select * from turmacem where siglaarea='" & strSetor & "'", conexao, adOpenStatic, adLockReadOnly
    
    Do While Not rstTurma.EOF
    
        strSelect = ""
        strCondicao = ""
        strCondicaoUsina = VerificaAreaAtuacao
        
        If rstTurma!Turma <> "MEC7" Then
            
            Set rst = New ADODB.Recordset
            
            If (rstTurma!Turma = "OFI") Or (rstTurma!Turma = "ENR") Then
                strCondicaoComum = "WHERE (DESTAQUE <> 1) AND (PEDS <> 'LM') AND (USERS LIKE '%" & rstTurma!Turma & "%') AND " & strCondicaoManutencao
            Else
                strCondicaoComum = "WHERE (DESTAQUE <> 1) AND (PEDS <> 'LM') AND (USERS LIKE '%" & strSetor & "%') AND " & strCondicaoManutencao & strCondicaoUsina
            End If
            
            strSelect = "Select count(ods) as numero from ods "
            strCondicao = strCondicaoComum
            
            '1º - calcula quant realizado
            strCondicao = strCondicao & "and (fecha >='" & strInicioPeriodo & "') and (fecha <='" & strFimPeriodo & "') "
            rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
            intRealizado = rst!Numero
            rst.Close
            
            '2º - calcula realizado antecipado de periodos posteriores
            strCondicao = strCondicao & "and (pfech > '" & strFimPeriodo & "')"
            rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
            intRealizadoAntecipado = rst!Numero
            rst.Close
            
            strCondicao = strCondicaoComum
            
            '1ºa - calcula realizado em periodos anteriores
            strCondicao = strCondicao & "AND (pfech >='" & strInicioPeriodo & "') and (pfech <='" & strFimPeriodo & "') "
            strCondicao = strCondicao & "and (fecha <'" & strInicioPeriodo & "')"
            rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
            intRealizado = intRealizado + rst!Numero
            rst.Close
            
            
            strCondicao = strCondicaoComum
                        
            '4º - calcula abertas e com previsão para o proprio mes
            strCondicao = strCondicao & "AND (pfech >='" & strInicioPeriodo & "') and (pfech <='" & strFimPeriodo & "') "
            strCondicao = strCondicao & "and (pedd >='" & strInicioPeriodo & "')"
            rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
            intAPP = rst!Numero
            rst.Close
            
            strCondicao = strCondicaoComum
            
            '3º - calcula previsão inicial
            strCondicao = strCondicao & "AND (pfech >='" & strInicioPeriodo & "') and (pfech <='" & strFimPeriodo & "') "
            strCondicao = strCondicao & "and (pedd <'" & strInicioPeriodo & "')"
            rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
            intPI = rst!Numero
            rst.Close
          
            '5º - calcula alteradas prev.termino do mes para outro mes
            strSelect = "SELECT distinct Count(ODS_Alt.ODS) AS numero FROM ODS_Alt INNER JOIN ODS ON ODS_Alt.ODS = ODS.ODS "
            strCondicao = "Where (CAMPO = 'Previsão de término') and (DESTAQUE <> 1) "
            strCondicao = strCondicao & "and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & "') "
            strCondicao = strCondicao & "and (de >='" & strInicioPeriodo & "') and (de <='" & strFimPeriodo & "') "
            strCondicao = strCondicao & "And (PARA >'" & strFimPeriodo & "') "
            
            If (rstTurma!Turma = "OFI") Or (rstTurma!Turma = "ENR") Then
                strCondicao = strCondicao & "And (Users Like '%" & rstTurma!Turma & "%') AND " & strCondicaoManutencao
            Else
                strCondicao = strCondicao & "And (Users Like '%" & strSetor & "%') AND " & strCondicaoManutencao & strCondicaoUsina
            End If
            
            rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
            intAlt = rst!Numero
            rst.Close
        
            'calcula previsão inicial
            intTP = intPI + intAPP + intAlt
            
            strCondicao = strCondicaoComum
            
            'calcula indisponiveis
            strSelect = "Select count(ods) as numero from ods "
            strCondicao = strCondicao & "AND (pfech >='" & strInicioPeriodo & "') and (pfech <='" & strFimPeriodo & "') "
            strCondicao = strCondicao & "and indisponivel <> 0 "
            rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
            intIndisp = rst!Numero
            rst.Close
            
            
            'calcula alteradas prev.termino do mes para outro mes indisponiveis

            strSelect = "SELECT distinct Count(ODS_Alt.ODS) AS numero FROM ODS_Alt INNER JOIN ODS ON ODS_Alt.ODS = ODS.ODS "
            strCondicao = "Where (CAMPO = 'Previsão de término') and (DESTAQUE <> 1) "
            strCondicao = strCondicao & "and (data >'" & Format(DateAdd("d", 3, Format(strInicioPeriodo, "mm/dd/yyyy")), "mm/dd/yyyy") & "') "
            strCondicao = strCondicao & "and (de >='" & strInicioPeriodo & "') and (de <='" & strFimPeriodo & "') "
            strCondicao = strCondicao & "And (PARA >'" & strFimPeriodo & "') "
            
            If (rstTurma!Turma = "OFI") Or (rstTurma!Turma = "ENR") Then
                strCondicao = strCondicao & "And (Users Like '%" & rstTurma!Turma & "%') "
                strCondicao = strCondicao & "and indisponivel <> 0 AND " & strCondicaoManutencao
            Else
                strCondicao = strCondicao & "And (Users Like '%" & strSetor & "%') "
                strCondicao = strCondicao & "and indisponivel <> 0 AND " & strCondicaoManutencao & strCondicaoUsina
            End If
            
            rst.Open strSelect & strCondicao, cnn, adOpenStatic, adLockReadOnly
            intIndisp = intIndisp + rst!Numero
            rst.Close
            
            'calcula previstos possiveis
            intPP = intTP - intIndisp
            
            'calcula porcentagem
            If intPP <> 0 Then intRealPorc = (intRealizado - intRealizadoAntecipado) / intPP Else intRealPorc = 0
            
            
            Set rst = Nothing
            If GravarMes Then
                'atualiza todos os indices
                With rstIndices
                    .AddNew
                    !tipomanutencao = Trim(strTipoManutencao)
                    !mes = intMes
                    !ano = intAno
                    If Trim(rstSetor!SIGLA) = "CEM" Then
                        !setor = "TOTAL"
                    Else
                        !setor = Trim(rstSetor!area)
                    End If
                    !Turma = Trim(rstTurma!Turma)
                !prorrogado = intAlt
                    !previnicial = intPI
                    !abertasmes = intAPP
                    !totalprevisto = intTP
                    !indisponivel = intIndisp
                    !prevpossivel = intPP
                    !realizadoquant = intRealizado
                    !realizadoantecipado = intRealizadoAntecipado
                    !realizadoporcent = intRealPorc
                    .UpdateBatch adAffectCurrent
                End With
            Else
                'atualiza todos os indices na tabela temporária
                With rstIndicesTemp
                    .AddNew
                    !mes = intMes
                    !ano = intAno
                    If Trim(rstSetor!SIGLA) = "CEM" Then
                        !setor = "TOTAL"
                    Else
                        !setor = Trim(rstSetor!area)
                    End If
                    !Turma = Trim(rstTurma!Turma)
                !prorrogado = intAlt
                    !previnicial = intPI
                    !abertasmes = intAPP
                    !totalprevisto = intTP
                    !indisponivel = intIndisp
                    !prevpossivel = intPP
                    !realizadoquant = intRealizado
                    !realizadoantecipado = intRealizadoAntecipado
                    !realizadoporcent = intRealPorc
                    .UpdateBatch adAffectCurrent
                End With
            End If
        End If
        rstTurma.MoveNext
    Loop
End Function

Function VerificaAreaAtuacao() As String
With rstTurma

    VerificaAreaAtuacao = " and (usina='" & !areaatuacao1 & "'"
    If Not IsNull(!areaatuacao2) Then VerificaAreaAtuacao = VerificaAreaAtuacao & " or usina='" & !areaatuacao2 & "'"
    If Not IsNull(!areaatuacao3) Then VerificaAreaAtuacao = VerificaAreaAtuacao & " or usina='" & !areaatuacao3 & "'"
    If Not IsNull(!areaatuacao4) Then VerificaAreaAtuacao = VerificaAreaAtuacao & " or usina='" & !areaatuacao4 & "'"
    If Not IsNull(!areaatuacao5) Then VerificaAreaAtuacao = VerificaAreaAtuacao & " or usina='" & !areaatuacao5 & "'"
    If Not IsNull(!areaatuacao6) Then VerificaAreaAtuacao = VerificaAreaAtuacao & " or usina='" & !areaatuacao6 & "'"
    If Not IsNull(!areaatuacao7) Then VerificaAreaAtuacao = VerificaAreaAtuacao & " or usina='" & !areaatuacao7 & "'"
    If Not IsNull(!areaatuacao8) Then VerificaAreaAtuacao = VerificaAreaAtuacao & " or usina='" & !areaatuacao8 & "'"
    If Not IsNull(!areaatuacao9) Then VerificaAreaAtuacao = VerificaAreaAtuacao & " or usina='" & !areaatuacao9 & "'"
    If Not IsNull(!areaatuacao10) Then VerificaAreaAtuacao = VerificaAreaAtuacao & " or usina='" & !areaatuacao10 & "'"
    VerificaAreaAtuacao = VerificaAreaAtuacao & ")"
    
End With
End Function
Sub CriaPlanilha()
    Dim rst As New ADODB.Recordset
   Dim fApp As Excel.Application
   Dim fBook As Excel.Workbook
   Dim fSheet As Excel.Worksheet

    'Carregar o Excel:
    Set fApp = CreateObject("Excel.Application")
    'Crie um WorkBook:
    Set fBook = fApp.Workbooks.Open(CaminhoDestino & "\AcompPrazos1.xls")
    'Defina Uma nova Planilha
    Set fSheet = fApp.ActiveWorkbook.Sheets("Dados")
    rstIndicesTemp.MoveFirst
    fSheet.Cells(2, 7) = Label2
    fSheet.Cells(3, 7) = UCase(MonthName(rstIndicesTemp!mes)) & "/" & rstIndicesTemp!ano
    X = 5
    Do While Not rstIndicesTemp.EOF
        For Y = 1 To rstIndicesTemp.Fields.Count
            fSheet.Cells(X, Y) = rstIndicesTemp(Y - 1)
        Next Y
    
    X = X + 1
    
    rstIndicesTemp.MoveNext
    Loop

   fApp.Visible = True
   fSheet.Visible = True
    Set fSheet = Nothing

   'Limpe as variáveis de Objeto:
   Set fSheet = Nothing
   Set fBook = Nothing
   Set fApp = Nothing
End Sub

