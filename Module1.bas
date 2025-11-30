Attribute VB_Name = "Module1"
'Conexão
Global cnn As New ADODB.Connection
Global cnnFom As New ADODB.Connection
Global cnnShape As New ADODB.Connection

'utilizadas em ods
Global rstOds As ADODB.Recordset
Global rstGuiaEntrega As New ADODB.Recordset
Global booVerguia As Boolean
Global strTitulo As String
Global strTipoLista As String 'ODSs Normais, Canceladas ou Obsoletas
Global strTipoListaContratos As String 'contratos Normais, Canceladas ou Obsoletas
Global strCaptionLista As String 'Cabeçalho da lista
Global strLocal As String
Global odsCampos As String
Global odsTabela As String
Global odsFiltro As String
Global odsOrdem As String
Global strOperacaoPlanejamento As String
Global strOperacaoInformacao As String
Global strFormulario As String
Global rstInformacao As New ADODB.Recordset
Global rstPlanejamentoOds As New ADODB.Recordset
Global limite As String

'utilizadas em Contratos
Global contratosCampos As String
Global contratosTabela As String
Global contratosFiltro As String
Global contratosOrdem As String
Global contratosGerencia As Boolean
Global strOperacaContratos As String
Global CampoGerencia As String
Global strContratosEtapa As String

'utilizada em pedidos
Global rstPedidos As New ADODB.Recordset
Global rstPedidosLiberados As New ADODB.Recordset
Global strAlteraArea As String
Global rstAutorizaHe As New ADODB.Recordset
Global strLista As String

'utilizada em preventivas
Global rstPreventivas As New ADODB.Recordset
Global rstPreventivasEscopo As New ADODB.Recordset
Global booInclui As Boolean
Global booAltera As Boolean
Global booErro As Boolean

'utilizadas em relatórios com várias tabelas
Public rstShape As New ADODB.Recordset

'Utilizadas em relatórios
Global rsRelat As New ADODB.Recordset
Public rstExcel As New ADODB.Recordset

'Fundo fixo
Global rstEletrica As New ADODB.Recordset
Global rstIat As New ADODB.Recordset
Global rstMec As New ADODB.Recordset
Global rstEng As New ADODB.Recordset
Global rstCem As New ADODB.Recordset
Global rstFlot As New ADODB.Recordset
Global rstDiarias As New ADODB.Recordset
Global rstPlanejamento As New ADODB.Recordset
Global rstReciboAdiantamento As New ADODB.Recordset
Global rstFechamentos As New ADODB.Recordset
Global rstJustificativas As New ADODB.Recordset
Global dateFechamento As String
Global dateFecha As String
Global sglValorDisponivel As Single
Global strOperacao As String
Global TipoGasto As String

'pequenas compras
Global rstPeqCompras As New ADODB.Recordset
Global rstPeqComprasItens As New ADODB.Recordset
Global rstPeqComprasCompara As New ADODB.Recordset
Global cnnAccess As New ADODB.Connection
Global strOperacaoItens As String
Global strPalavraChave As String

'utilizadas no sistema fom
Global strConnectFom As String
Global rstFom As New ADODB.Recordset
Global intNumeroFom As Integer
Global fomCampos As String
Global fomTabela As String
Global fomFiltro As String
Global fomOrdem As String
Global strFomOperacao As String
Global booIsFom As Boolean

'geral
Global rstMensagem As New ADODB.Recordset
Global strMensagem As String
Global cIF As String
Global cDescr As String
Global cODS As String
Global lErro As Boolean
Global lTemAtivEmBranco As Boolean
Global cChamadoPor As String
Global cOperacao As String
Global lFaltaDadoRequerido As Boolean
Global cOperHoras As String
Global cStringConnect As String
Global cStringConnectShape As String
Global cCamposTabela As String
Global cCampos As String
Global cTabela As String
Global cFiltro As String
Global cOrdem As String
Global cFiltroOriginal As String
Global oObjeto As Object
Global cRetorno1 As String
Global cRetorno2 As String
Global cRetorno3 As String
Global cRetorno4 As String
Global vOldValue As Variant
Global lOk As Boolean
Global strPFecha As String
Global strPFechaFinal As String
Global cServerSQL As String
Global cUserSQL As String
Global cPassSQL As String

'Identificação do usuário
Global cUsuario As String 'sigla do usuário
Global cNomeUsuario As String
Global RegUsusario As Long
Global nNivelUsuario As Integer
Global cGrupoUsuario As String
Global cDireitodoUsuario As String
Global cSenha As String
Global cReg As Long
Global cPerfil As String
Global cUsuarioExterno As Boolean 'identifica se o usuário é do CEM ou não.
Global cTermica As Boolean
Global cPlanejamento As Boolean
Global cDiretor As Boolean
Global cGerencia As Boolean
Global cCoordenador As Boolean

'Usadas nos rel. gráficos
Global lArea, lGrafico, lQuerDatas As Boolean
Global cNomeRel As String
Global cDepPedido As String

'Constantes API
Public Const SW_MAXIMIZE = 3
Public Const SW_NORMAL = 1

'Declaracoes API
Private Declare Function ShowWindow Lib "user32.dll" _
(ByVal hwnd As Long, ByVal nCmdShow As Long) As Long

Private Declare Function FindWindow Lib "user32.dll" Alias "FindWindowA" _
(ByVal lpClassName As String, ByVal lpWindowName As String) As Long

Public Declare Function DeletePrinterConnection Lib "winspool.drv" Alias "DeletePrinterConnectionA" _
(ByVal pName As String) As Long

Private Declare Function GetUserName Lib "advapi32.dll" Alias "GetUserNameA" _
(ByVal lpBuffer As String, nSize As Long) As Long

Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" _
(ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, _
ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Declare Function GetComputerName Lib "kernel32" Alias "GetComputerNameA" _
(ByVal lpBuffer As String, nSize As Long) As Long

Declare Function GravaEntradaPrivIni Lib "kernel32" _
      Alias "WritePrivateProfileStringA" _
     (ByVal lpApplicationName As String, ByVal lpKeyName As Any, _
     ByVal lpString As Any, _
     ByVal lpFileName As String) As Long
Declare Function apiLeEntradaPrivIni Lib "kernel32" _
     Alias "GetPrivateProfileStringA" _
     (ByVal lpApplicationName As String, ByVal lpKeyName As Any, _
     ByVal lpDefault As String, _
     ByVal lpReturnedString As String, ByVal nSize As Long, _
     ByVal lpFileName As String) As Long
Declare Function GetVolumeInformation Lib "kernel32" _
     Alias "GetVolumeInformationA" _
     (ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer _
     As String, ByVal _
     nVolumeNameSize As Long, lpVolumeSerialNumber As Long, _
     lpMaximumComponentLength As Long, lpFileSystemFlags As Long, _
     ByVal lpFileSystemNameBuffer As String, _
     ByVal nFileSystemNameSize As Long) As Long
Declare Sub Sleep Lib "kernel32" (ByVal dwMS As Long)

Public Function OpenIt(frm As Form, ToOpen As String)

    ShellExecute frm.hwnd, "Open", ToOpen, &O0, &O0, 3
    
End Function
Function DescreveEquipamento(txtCodigo) As String
Dim rst As New ADODB.Recordset

    With rst
        Select Case Len(txtCodigo)
        Case Is = 4 'primeiro nivel
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = !DESCRICAO
            .Close
        Case Is = 7 'segundo nivel
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
        Case Is = 10 'terceiro nivel
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
        Case Is = 14
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
        Case Is = 17 'quarto nivel
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 17) & "'", cnn, adOpenStatic, adLockReadOnly
                If Not rst.EOF Then
                    DescreveEquipamento = DescreveEquipamento & !DESCRICAO
               End If
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
        Case Is = 20 'quito nivel
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 20) & "'", cnn, adOpenStatic, adLockReadOnly
                If Not rst.EOF Then
                    DescreveEquipamento = DescreveEquipamento & !DESCRICAO
                End If
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 17) & "'", cnn, adOpenStatic, adLockReadOnly
                If Not rst.EOF Then
                    DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                End If
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
            .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
            .Close
        Case Is = 23 'sexto nivel
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 23) & "'", cnn, adOpenStatic, adLockReadOnly
                        If Not rst.EOF Then
                            DescreveEquipamento = DescreveEquipamento & !DESCRICAO
                        End If
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 20) & "'", cnn, adOpenStatic, adLockReadOnly
                        If Not rst.EOF Then
                            DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                        End If
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 17) & "'", cnn, adOpenStatic, adLockReadOnly
                        If Not rst.EOF Then
                            DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                        End If
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
                        DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
                        DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
                        DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                        DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                    .Close
    
        Case Is = 26 'setimo nivel
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 26) & "'", cnn, adOpenStatic, adLockReadOnly
                        If Not rst.EOF Then
                            DescreveEquipamento = DescreveEquipamento & !DESCRICAO
                        End If
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 23) & "'", cnn, adOpenStatic, adLockReadOnly
                        If Not rst.EOF Then
                            DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                        End If
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 20) & "'", cnn, adOpenStatic, adLockReadOnly
                        If Not rst.EOF Then
                            DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                        End If
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 17) & "'", cnn, adOpenStatic, adLockReadOnly
                        If Not rst.EOF Then
                            DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                        End If
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 14) & "'", cnn, adOpenStatic, adLockReadOnly
                        DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 10) & "'", cnn, adOpenStatic, adLockReadOnly
                        DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 7) & "'", cnn, adOpenStatic, adLockReadOnly
                        DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                    .Close
                    .Open "select * from geral where codigo= '" & Mid(txtCodigo, 1, 4) & "'", cnn, adOpenStatic, adLockReadOnly
                        DescreveEquipamento = DescreveEquipamento & " / " & !DESCRICAO
                    .Close
        End Select
        
    End With


End Function

Sub ControlaCampos(frm As Form)
On Error GoTo SubFunc_Erro

    'Esta rotina controla se os objetos podem ou não ser editados
    'Incluí tb a chamada a VerComando p/ as Frames, assim não é preciso
    'controlar o direito às abas diretamente no form e caso o form tenha um cpo especial
    'que mereça controle pela VerComando, esse deve ser tratado internamente pelo
    'Open do form
    
    Dim ctl As Control
    Dim lExistemBotoes As Boolean
    Dim sClassType As String

    
    For Each ctl In frm.Controls
        With ctl
            sClassType = TypeName(ctl)
                
            If ctl.Name = "edProcura" Then
                lExistemBotoes = True
            End If
            
            If (cOperacao = "Visualizar" Or cGrupoUsuario = "SUPRIMENTOS") Then
                'Não pus a Frame pq preciso clicar na grade (caso da ODS)
                'As exceções (por ex.: um botão que deve estar sempre habilitado)
                'devem ser tratadas no Open do form
                If sClassType = "ComboBox" Or sClassType = "ListBox" Or _
                    sClassType = "TextBox" Or sClassType = "CheckBox" Or _
                    sClassType = "Subform" Or sClassType = "CommandButton" Or _
                    sClassType = "DTPicker" Then
                    If sClassType = "CheckBox" Or sClassType = "CommandButton" Or _
                        sClassType = "DTPicker" Then
                        ctl.Enabled = False
                    Else
                        ctl.Locked = True
                    End If
                End If
            
                'Tratamento especial p/ a grade
                If sClassType = "DataGrid" Then
                    ctl.AllowAddNew = False
                    ctl.AllowDelete = False
                    ctl.AllowUpdate = False
                End If
            End If
        End With
    Next ctl
        
    If lExistemBotoes Then
        frm.edProcura.Enabled = (cOperacao = "Visualizar")
        frm.edProcura.Locked = Not (cOperacao = "Visualizar")
        frm.btnOk.Enabled = True
        frm.btnSair.Enabled = True
        
        frm.btnPrimeiroReg.Enabled = (cOperacao = "Visualizar")
        frm.btnVoltaReg.Enabled = (cOperacao = "Visualizar")
        frm.btnAvancaReg.Enabled = (cOperacao = "Visualizar")
        frm.btnUltimoReg.Enabled = (cOperacao = "Visualizar")
        frm.btnLocalizar.Enabled = (cOperacao = "Visualizar")
     End If
    
SubFunc_Exit:
    Exit Sub

SubFunc_Erro:
    MsgBox Err.Description & Chr(13) & Chr(10) & "Encontrei problemas com o objeto " & ctl.Name & Chr(13) & Chr(10) & "No formulário " & frm.Name
    Resume SubFunc_Exit
End Sub

Function Requerido(frm As Form) As Boolean
    Dim ctl As Control
    Dim lPassou As Boolean
    Dim cCampos As String

On Error GoTo Requerido_Err
    lPassou = True

    For Each ctl In frm.Controls
        With ctl
            If .Tag <> "" Then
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
        
    If Not lPassou Then
        MsgBox "Desculpe-me mas você deve preencher os campos obrigatórios" & Chr(13) & Chr(10) & _
                "Os campos abaixo ficarão em destaque" & Chr(13) & Chr(10) & _
                Mid(cCampos, 1, Len(cCampos) - 2)
    End If
    
    Requerido = lPassou
    
Requerido_Exit:
    Exit Function

Requerido_Err:
    'Aqui acontece uma coisa estranha...por algum motivo a base não me manda o conteúdo
    'do arquivo, desviado o prg Ex.: ODS 625
    If cUsuario = "Admin" Then
        MsgBox Err.Description & Chr(13) & Chr(10) & "Encontrei problemas com o campo " & ctl.Name & Chr(13) & Chr(10) & "No formulário " & frm.Name
    End If
    Resume Requerido_Exit
    
End Function

Function EmUso(cCpo As String, rst As Adodc) As Boolean
On Error GoTo Err_Func
    If cCpo <> "" And cCpo <> cUsuario And cUsuario <> "Admin" Then
        MsgBox "Desculpe-me, mas o usuário " & cCpo & " está editando este registro"
        EmUso = True
    Else
        'Gravo a informação p/ o próximo acesso
        rst.Recordset.Fields("SIGLA") = cUsuario
        rst.Recordset.Update
    End If
    
    Exit Function
    
Err_Func:
    'MsgBox "Número do erro: " & Err.Number & " - " & _
    '       Err.Description
    Resume Exit_Func
    
Exit_Func:
    
    'EmUso = True
    'Exit Function
    
End Function

Function VerComando(cComando As String, Operacao As String, lMens As Boolean, Optional lCriar As Boolean = True) As Boolean
    'Esta rotina verifica se o usuário tem direitos para executar um det. procedimento
    'Eu só criei uma tabela com o nível exigido pela rotina, apenas para facilitar a
    'manutenção por parte do administrador, na verdade não haveria necessidade caso
    'eu mandasse o nivel como parâmetro
    'Em mar/04 criei o grupo de usuários depois da liberação do módulo p/ entrada de
    'outras gerências
    'Parâmetros: cComando = o nome do form. e comando a ser verificado (ex.: ODS.Open)
    '               Operacao = V-Visualizar, I-Incluir, A-Alterar, E-Excluir
    '               lMens = se quer que a rotina emita a mensagem de erro
    '               lCriar = se quer que a rotina crie o comando caso não o encontre (ver Comando_AfterUpdate)
    
    
On Error GoTo VerComando_Err
    Dim rst As New ADODB.Recordset
    Dim cMens As String
    Dim cDescOp As String
    Dim cTitulo As String
        
    rst.Open "SELECT * " & _
        "FROM Comandos WHERE Comandos.Comando=" & "'" & cComando & "'", cnn, adOpenKeyset, adLockPessimistic
    
    If (rst.EOF) Then
        If lCriar Then      'Se não achar nenhum registro, cria-o com um padrão
            rst.AddNew
            rst!NomeForm = Mid(cComando, 1, (InStr(cComando, ".") - 1))
            rst!Comando = cComando
            rst!Descrição = Mid(cComando, (InStr(cComando, ".") + 1), Len(cComando))
            rst!NivelRequerido = 3
            rst!Gruporequerido = "CEM"
            rst.Update
        Else
            If lMens Then
                MsgBox "Desculpe-me mas o comando " & cComando & "não foi criado. Avise o Administrador"
            End If
            
            rst.Close
            VerComando = False
            Exit Function
        End If
    End If
    
    Select Case Operacao
        Case "V"
            cDescOp = "VISUALIZAÇÃO"
            cOperacao = "Visualizar"
        Case "A"
            cOperacao = "Alterar"
            cDescOp = "Alterar"
        Case "I"
            cOperacao = "Incluir"
            cDescOp = "INCLUSÃO"
        Case "E"
            cOperacao = "Excluir"
            cDescOp = "EXCLUSÃO"
        Case "X"
            'Condição especial apenas para testar acesso ao campo ou rotina
            'sem alterar a var. cOperacao.
            'Verif. uso na ControlaCampos, PedidosVisual, ComprasVisual, etc.
            '(procure por VerComando usando "X")
            
            cDescOp = "ACESSO/ALTERAÇÃO"
            'Observe que daqui p/ frente eu altera a Operacao, não cOperacao!!!
            Operacao = "A"
    End Select
        
    'Se for Admin já cai fora... eu não o coloquei no início devido ao uso em Comando_BeforeUpdate
    If cUsuario = "Admin" Then
        VerComando = True
        Exit Function
    End If
    
    If InStr(cGrupoUsuario, "COORDENADORES") = 0 And InStr(cGrupoUsuario, rst!Gruporequerido) = 0 Then
        cTitulo = "Verificação de direito de grupo"
        cMens = "Você tentou abrir um formulário ou controle ( " & cComando & " ) ao qual não tem direito" & Chr(13) & Chr(10) & "Grupo requerido: " & rst!Gruporequerido
    ElseIf nNivelUsuario < rst!NivelRequerido Then
        cTitulo = "Verificação de nível de usuário"
        cMens = "O nível deste usuário não permite a execução da rotina de " & cDescOp
    ElseIf InStr(cDireitodoUsuario, Operacao) = 0 Then
        cTitulo = "Verificação de direito a execução da rotina"
        cMens = "Este usuário não tem direito para executar a rotina de " & cDescOp
    Else
        cMens = ""
    End If
    
    If lMens And (cMens <> "") Then
        MsgBox cMens & Chr(13) & Chr(10) & Chr(13) & Chr(10) & "Avise o administrador do sistema", , cTitulo
    End If
    
    rst.Close
    
    VerComando = (cMens = "")
    
VerComando_Exit:
    Exit Function

VerComando_Err:
    MsgBox Err.Description
    Resume VerComando_Exit
            
End Function

Function IsLoaded(ByVal strFormName As String) As Integer
    Dim i As Integer
    
    For i = 0 To Forms.Count - 1
         If Forms(i).Name = strFormName Then
            IsLoaded = True
            Exit For
        End If
     Next i
End Function

Sub GravaCacheIni(NomeDoINI As String)
    Dim Ret As Integer
    Ret = GravaEntradaPrivIni(0&, 0&, 0&, NomeDoINI)
End Sub

Function LeEntradaPrivIni(Secao As String, Entrada As String, _
    ByVal ValorDefault As String, NomeDoINI As String) As String
    Dim Temp As String * 255
    Dim Ret As Long
    Ret = apiLeEntradaPrivIni(Secao, Entrada, ValorDefault, _
         Temp, Len(Temp), NomeDoINI)
    If Ret Then
       LeEntradaPrivIni = Left$(Temp, Ret)
    End If
End Function

Public Sub VinculaCampos(rst As ADODB.Recordset, frm As Form)
Dim objObjeto As Object

    For Each objObjeto In frm.Controls
        If TypeOf objObjeto Is TextBox Or TypeOf objObjeto Is CheckBox Or TypeOf objObjeto Is ComboBox Then
        
            If objObjeto.Tag = "" Then Set objObjeto.DataSource = rst
            
        End If
    Next
    
End Sub
Public Function Diretor() As Boolean
Dim pode As Boolean
Dim rst As ADODB.Recordset

    pode = False
    
    Set rst = New ADODB.Recordset
    rst.Open "select * from viewDiretor where registro=" & RegUsusario, cnn, adOpenStatic, adLockReadOnly
    If rst.RecordCount = 1 Then pode = True
    rst.Close
    Set rst = Nothing
    
    Diretor = pode

End Function

Public Function Gerencia() As Boolean
Dim pode As Boolean
Dim rst As ADODB.Recordset

    pode = False
    
    Set rst = New ADODB.Recordset
    rst.Open "select * from viewGerenteCoordenador where registro=" & RegUsusario, cnn, adOpenStatic, adLockReadOnly
    If rst.RecordCount = 1 Then pode = True
    rst.Close
    Set rst = Nothing
    
    Gerencia = pode

End Function
Public Function Coordenador() As Boolean
Dim pode As Boolean
Dim rst As ADODB.Recordset

    pode = False
    
    Set rst = New ADODB.Recordset
    rst.Open "select * from viewCoordenadores where registro=" & RegUsusario, cnn, adOpenStatic, adLockReadOnly
    If rst.RecordCount = 1 Then pode = True
    rst.Close
    Set rst = Nothing
    
    Coordenador = pode

End Function

Public Function Planejamento() As Boolean
Dim pode As Boolean
Dim rst As ADODB.Recordset

    pode = False
    
    Set rst = New ADODB.Recordset
    rst.Open "select * from PessoalPlanejamento where registro=" & RegUsusario, cnn, adOpenStatic, adLockReadOnly
    If rst.RecordCount = 1 Then pode = True
    rst.Close
    Set rst = Nothing
    
    Planejamento = pode

End Function
Function CalcTempo(DataIni As Date, DataTerm As Date, HorIni, HorTerm)
Dim intMinutos As Integer
Dim intHoras As Integer
Dim intDias As Integer

    booErro = False
    
    intMinutos = DateDiff("n", HorIni, HorTerm)
    intHoras = intMinutos \ 60
    intMinutos = intMinutos Mod 60
    intDias = DateDiff("d", DataIni, DataTerm)
    
    If DataIni = DataTerm Then
    'se a data for igual
        'verifica erro
        If intMinutos < 0 Or intHoras < 0 Then
            booErro = True
            MsgBox "A hora de inicio não pode ser maior que a hora de termino.", , " LTB "
            Exit Function
        End If
        
        If intMinutos = 0 Then
            CalcTempo = intHoras & " Hora(s)"
        Else
            If intHoras = 0 Then
                CalcTempo = intMinutos & " minuto(s)"
            Else
                CalcTempo = intHoras & " Hora(s) e " & intMinutos & " minuto(s)"
            End If
        End If
        
    Else
    
        If intHoras > 7 Then
            intDias = intDias + 1
            CalcTempo = intDias & " Dia(s)"
        Else
            If intMinutos < 0 Or intHoras < 0 Then booErro = True
            If Not booErro Then
                If intMinutos = 0 Then
                    CalcTempo = intDias & " Dia(s) e " & intHoras & " Hora(s)"
                Else
                    CalcTempo = intDias & " Dia(s), " & intHoras & " Hora(s) e " & intMinutos & " minuto(s)"
                End If
            Else
                CalcTempo = intDias & " Dia(s)"
            End If
            If booErro Then booErro = False
        End If
        
    End If

End Function

Public Function PegaImpressoraPadrao() As String
Dim strReturn   As String
Dim prnDefault  As Printer
    
On Error GoTo ErrorHandler
    strReturn = vbNullString
    Set prnDefault = Printer
    strReturn = prnDefault.DeviceName
       
CleanExit:
    If Not prnDefault Is Nothing Then
        Set prnDefault = Nothing
    End If

    PegaImpressoraPadrao = strReturn

    Exit Function

ErrorHandler:
    MsgBox "Error No: " & Err.Number & vbCrLf & Err.Description, vbOKOnly + vbCritical, "Erro!"
    Err.Clear
    Resume CleanExit
End Function

Public Function MudaImpressoraPadrao(ByVal v_strPrinterPath As String) As Boolean
Dim blnReturn   As Boolean
Dim objNetwork  As Object
Dim i As Integer
    
On Error GoTo ErrorHandler
    blnReturn = False
    Set objNetwork = CreateObject("WScript.Network")
    objNetwork.SetDefaultPrinter v_strPrinterPath
    blnReturn = True

CleanExit:

    If Not objNetwork Is Nothing Then
        Set objNetwork = Nothing
    End If

    MudaImpressoraPadrao = blnReturn

    Exit Function

ErrorHandler:
    MsgBox "Error No: " & Err.Number & vbCrLf & Err.Description, vbOKOnly + vbCritical, "Erro!"
    Err.Clear
    Resume CleanExit
    
End Function
Public Function ArquivoExiste(ByVal Caminho As String, Optional ByVal SomenteDiretorio As Boolean = False) As Boolean
    On Error Resume Next
    If SomenteDiretorio Then
        ArquivoExiste = GetAttr(Mid(Caminho, 1, InStrRev(Caminho, ""))) And vbDirectory
    Else
        ArquivoExiste = GetAttr(Caminho)
    End If
    On Error GoTo 0
End Function
Public Function sUserID() As String
     
     Dim sBuffer As String
     Dim lSize As Long
     sBuffer = Space$(255)
     lSize = Len(sBuffer)
     GetUserName sBuffer, lSize
     If lSize > 0 Then
          sUserID = Left$(sBuffer, lSize - 1)
     End If

End Function

' Essa função irá retornar apenas o path de uma string que
' contenha o path e o nome do arquivo
Function ParsePath(sPathIn As String) As String
Dim i As Integer

   For i = Len(sPathIn) To 1 Step -1
      If InStr(":\", Mid$(sPathIn, i, 1)) Then Exit For
   Next
   ParsePath = Left$(sPathIn, i)

End Function

' Essa função irá retornar apenas o nome do arquivo de uma
' string que contenha o path e o nome do arquiva
Function ParseFileName(sFileIn As String) As String
Dim i As Integer

   For i = Len(sFileIn) To 1 Step -1
      If InStr("\", Mid$(sFileIn, i, 1)) Then Exit For
   Next
   ParseFileName = Mid$(sFileIn, i + 1, Len(sFileIn) - i)

End Function

' E essa função retorna a extensão de uma determinada string
Function GetFileExt(sFileName As String) As String
Dim P As Integer

    For P = Len(sFileName) To 1 Step -1
        'Find the last ocurrence of "." in the string
        If InStr(".", Mid$(sFileName, P, 1)) Then Exit For
    Next
    
    GetFileExt = Right$(sFileName, Len(sFileName) - P)

End Function
Function UnidadeHB(CodigoEquip As String) As String
        Select Case CodigoEquip
            Case 171 To 173
                UnidadeHB = 1
            Case 174 To 176
                UnidadeHB = 2
            Case 177 To 179
                UnidadeHB = 3
            Case 180 To 182
                UnidadeHB = 4
            Case 183 To 185
                UnidadeHB = 5
            Case 186 To 188
                UnidadeHB = 6
            Case 189 To 191
                UnidadeHB = 7
            Case 192 To 194
                UnidadeHB = 8
            Case Is = 227
                UnidadeHB = 11
            Case Is = 228
                UnidadeHB = 12
            Case Is = 229
                UnidadeHB = 13
            Case Is = 230
                UnidadeHB = 14
            Case Is = 231
                UnidadeHB = 15
            Case Is = 232
                UnidadeHB = 16
            Case Else
                UnidadeHB = "G"
        End Select
End Function
Public Function ContarArquivo(m_sPath As String, m_bIncludeSubFolder As Boolean) As Long
    On Error GoTo ErrorHandler
    Const m_sProcName As String = "ContarArquivo"
    Dim m_oFSO As Object
    Dim m_oFolder As Object
    Dim m_sCurrentFolder As String
    Dim m_lIndex As Long
    Dim m_oSubFolder As Object

    Set m_oFSO = CreateObject("Scripting.FileSystemObject")
    m_sCurrentFolder = m_sPath
    If m_oFSO.FolderExists(m_sCurrentFolder) Then
        Set m_oFolder = m_oFSO.GetFolder(m_sCurrentFolder)
        If m_bIncludeSubFolder = True Then
            If m_oFolder.SubFolders.Count = 0 Then ContarArquivo = ContarArquivo + m_oFolder.Files.Count
            For Each m_oSubFolder In m_oFolder.SubFolders
                ContarArquivo = ContarArquivo + ContarArquivo(m_oSubFolder.Path, True)
            Next
        Else
            ContarArquivo = ContarArquivo + m_oFolder.Files.Count
        End If
    End If
    Set m_oFSO = Nothing
    Exit Function
ErrorHandler:
    Set m_oFSO = Nothing
    Call Err.Raise(Err.Number, m_sProcName & "::" & Err.Source, Err.Description & "::")
End Function

Function G_NomeComputador() As String
On Error GoTo Err_G_NomeComputador
    Dim sBuffer As String
    Dim lBufSize As Long
    Dim lStatus As Long
    
    lBufSize = 255
    sBuffer = String$(lBufSize, " ")
    lStatus = GetComputerName(sBuffer, lBufSize)
    G_NomeComputador = ""
    If lStatus <> 0 Then
       G_NomeComputador = Trim(Left(sBuffer, lBufSize))
    End If
    If G_NomeComputador = "" Then G_NomeComputador = "Não Logado"
    Exit Function
Err_G_NomeComputador:
    G_NomeComputador = "Não Logado"
End Function
Function TrataDatas(ByVal DATA As String)

    TrataDatas = Mid(DATA, 4, 2) & "/" & Mid(DATA, 1, 2) & "/" & Mid(DATA, 7, 4)

End Function

