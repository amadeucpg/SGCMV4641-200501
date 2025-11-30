VERSION 5.00
Begin VB.Form frmPlanejamento 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   5910
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11895
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5910
   ScaleWidth      =   11895
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin VB.CommandButton btnRetornaNivel 
      Height          =   195
      Left            =   1290
      Picture         =   "Planejamento.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   975
      Width           =   390
   End
   Begin VB.CommandButton btnAvancaNivel 
      Height          =   195
      Left            =   1680
      Picture         =   "Planejamento.frx":01A2
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   975
      Width           =   375
   End
End
Attribute VB_Name = "frmPlanejamento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
    Dim nDifDiasCron As Integer
    Dim nDifDiasAtiv As Integer
    Dim nTamanhoCron As Integer
    Dim lVerErro As Boolean

Private Sub cmbTamanho_Change()
    cmbTamanho_LostFocus
End Sub

Private Sub cmbTamanho_LostFocus()
'Como o on change só funciona se for digitado, tem-se que alterar e dar tab...
On Error GoTo Err_Sub

    If Me.cmbTamanho = "0%" Then
        Me.retBase.Left = 7300
        Me.retBase.Width = 4250
        Frame1.Width = 12200
        'Me.dgSubAtiv.Width = 12200
        'Me.dgItens.Width = 12200
        Me.chkSubAtiv.Visible = True
        Me.PIC.Visible = True
        Me.PInicio.Visible = True
        Me.PFECH.Visible = True
        Me.FECHA.Visible = True
        'Me.chkDestaque.Visible = True
        'Me.lblRetCliData1.Visible = True
        'Me.lblRetCliData2.Visible = True
        'Me.lblretCronogramaPData1.Visible = True
        'Me.lblretCronogramaPData2.Visible = True
        'Me.lblretCronogramaRData1.Visible = True
        'Me.lblretCronogramaRData2.Visible = True
        If chkSubAtiv.Value = -1 Then
            btnAvancaNivel.Visible = True
            btnRetornaNivel.Visible = True
        End If
    ElseIf Me.cmbTamanho = "50%" Then
        Me.retBase.Left = 7300
        Me.retBase.Width = 4250
        Frame1.Width = 6800
        'Me.dgSubAtiv.Width = 6800
        'Me.dgItens.Width = 6800
        Me.chkSubAtiv.Visible = True
        Me.PIC.Visible = True
        Me.PInicio.Visible = True
        Me.PFECH.Visible = True
        Me.FECHA.Visible = True
        'Me.chkDestaque.Visible = True
        'Me.lblRetCliData1.Visible = True
        'Me.lblRetCliData2.Visible = True
        'Me.lblretCronogramaPData1.Visible = True
        'Me.lblretCronogramaPData2.Visible = True
        'Me.lblretCronogramaRData1.Visible = True
        'Me.lblretCronogramaRData2.Visible = True
        If chkSubAtiv.Value = -1 Then
            btnAvancaNivel.Visible = True
            btnRetornaNivel.Visible = True
        End If
    ElseIf Me.cmbTamanho = "75%" Then
        Me.retBase.Left = 5000
        Me.retBase.Width = 5800
        Frame1.Width = 3300
        'Me.dgSubAtiv.Width = 3300
        'Me.dgItens.Width = 3300
        Me.chkSubAtiv.Visible = True
        Me.PIC.Visible = True
        Me.PInicio.Visible = False
        Me.PFECH.Visible = False
        Me.FECHA.Visible = False

        'Me.chkDestaque.Visible = False
        'Me.lblRetCliData1.Visible = True
        'Me.lblRetCliData2.Visible = True
        'Me.lblretCronogramaPData1.Visible = True
        'Me.lblretCronogramaPData2.Visible = True
        'Me.lblretCronogramaRData1.Visible = True
        'Me.lblretCronogramaRData2.Visible = True
        If chkSubAtiv.Value = -1 Then
            btnAvancaNivel.Visible = True
            btnRetornaNivel.Visible = True
        End If
    ElseIf Me.cmbTamanho = "100%" Then
        Me.retBase.Left = 2500
        Me.retBase.Width = 8100
        Frame1.Width = 500
        'Me.dgSubAtiv.Width = 500
        'Me.dgItens.Width = 500
        Me.chkSubAtiv.Visible = False
        'Me.edPIC2.Visible = False
        'Me.edPROGR_INiCIO2.Visible = False
        'Me.edPFECH2.Visible = False
        'Me.edFECHA2.Visible = False
        'Me.chkDestaque.Visible = False
        'Me.lblRetCliData1.Visible = False
        'Me.lblRetCliData2.Visible = False
        'Me.lblretCronogramaPData1.Visible = False
        'Me.lblretCronogramaPData2.Visible = False
        'Me.lblretCronogramaRData1.Visible = False
        'Me.lblretCronogramaRData2.Visible = False
        
        'btnAvancaNivel.Visible = False
        'btnRetornaNivel.Visible = False
    End If
    
    AcertaCab
Exit_Sub:
    Exit Sub

Err_Sub:
    'Caso o Undo não esteja disponível, gerará um erro, assim
    'Unload Me
    
    Resume Exit_Sub
End Sub
Private Sub chkSubAtiv_Click()
    'If IsNull(AtivRef) Then
    '    chkSubAtiv.Value = 0
    '    MsgBox "Desculpe-me mas, não posso mostrar as sub-atividades desta atividade"
    '    Exit Sub
    'End If
    
    'btnRetornaNivel.Visible = (chkSubAtiv.Value = -1)
    'btnAvancaNivel.Visible = (chkSubAtiv.Value = -1)
    Me.dgSubAtiv.Visible = (chkSubAtiv.Value = 1)
    Me.Frame2.Visible = (chkSubAtiv.Value = 1)
    Me.Frame1.Visible = Not (chkSubAtiv.Value = 1)
    
    'Me.me.lblNivel.Caption = 1
    'Me.NivelSubAtiv = Me.AtivRef
    
    If chkSubAtiv.Value = 1 Then   'mostra as sub-atividades
        Me.btnRetornaNivel.Enabled = False
        
        InibeRetang2
        CalculaRet cAoe, 1
    Else
        InibeRetang2
        CalculaRet cAoe, Val(Me.PrimeiraAtivRef)
    End If

End Sub

Sub AcertaCab()
    Dim cNome As String
    Dim dDataI As Date
    Dim dDataC As Date
    
On Error GoTo AcertaCab_Err
    lErro = False
    
    If IsNull(Me.PFECH) Or Me.PFECH = "" Then
       Exit Sub
    End If
    
    'As atividades
    'Inibe todos os retangulos chamados retAtiv..
    InibeRetang
    
    'Análise do cabeçalho
    'Utilizo o retBase pq os outros ter'~ao seu tamanho alterado
    nTamanhoCron = Me.retBase.Width
    
    If IsNull(Me.PIC) Or IsNull(Me.PInicio) Or IsNull(Me.PFECH) Or _
        (Me.PIC > Me.PFECH) Or (Me.PIC > Me.FECHA) Or (Me.FECHA > CStr(Date)) Or _
        (Me.PInicio > Me.PFECH) Or (Me.PInicio > Me.FECHA) Or _
        (Me.PFECH < Me.PIC) Or (Me.PFECH < Me.PInicio) Or _
        (Me.FECHA < Me.PIC) Or (Me.FECHA < Me.PInicio) Then
        lErro = True
        frmOdsVisual.edProcura = cAoe
        Me.chkSubAtiv.Enabled = False
        Me.retCli.Visible = False
        Me.lblCronogramaP.Caption = "Erro nas datas desta ODS"
        Me.lblCronogramaR.Caption = "Erro nas datas desta ODS"
        
        Exit Sub
    End If
    
    If Not lErro Then
        'Forms![ODS].dgItens.Form!btnPrimeiroReg.Enabled = False
        'Forms![ODS].dgItens.Form!btnUltimoReg.Enabled = False
        'Forms![ODS].dgItens.Form!btnVoltaReg.Enabled = False
        'Forms![ODS].dgItens.Form!btnAvancaReg.Enabled = False
    End If
    
    Me.retCli.Visible = True
    Me.chkSubAtiv.Enabled = True
    
    If IsNull(Me.FECHA) Or Me.FECHA = "" Then
       dDataC = Date
    Else
       dDataC = Me.FECHA
    End If
  
    'Isto pode acontecer qdo a data de conclusão está vazia
    If dDataC > Me.PFECH Then
        If Me.PIC < Me.PInicio Then
            nDifDiasCron = DateDiff("d", Me.PIC, dDataC)
        Else
            nDifDiasCron = DateDiff("d", Me.PInicio, dDataC)
        End If
    Else
        If Me.PIC < Me.PInicio Then
            nDifDiasCron = DateDiff("d", Me.PIC, Me.PFECH)
        Else
            nDifDiasCron = DateDiff("d", Me.PInicio, Me.PFECH)
        End If
    End If
    
    If nDifDiasCron < 1 Then
       nDifDiasCron = 1
    End If

    AcertaRetang "retCli", Me.PIC, Me.PFECH, Me.PFECH, False
    AcertaRetang "retCronogramaP", Me.PInicio, Me.PFECH, Me.PFECH, False
    Me.lblCronogramaP.Caption = "Cron. previsto para término em " + CStr(nDifDiasAtiv) + " dia(s)"
    AcertaRetang "retCronogramaR", Me.PInicio, dDataC, Me.PFECH, True
    
    If Me.PIC <= Me.PInicio Then
        Me.retCli.Left = Me.retBase.Left
        
        If dDataC <= Me.PFECH Then
            Me.retCli.Width = Me.retBase.Width
        End If
        
        retCronogramaP.Left = Me.retCli.Left + Me.retCli.Width - Me.retCronogramaP.Width
    Else
        retCronogramaP.Left = Me.retBase.Left
    End If
    
    retCronogramaR.Left = Me.retCronogramaP.Left
    
    Me.lblRetCliData1.Left = Me.retCli.Left - 1000
    Me.lblRetCliData2.Left = Me.retCli.Left + Me.retCli.Width + 100
    Me.lblretCronogramaPData1.Left = Me.retCronogramaP.Left - 1000
    Me.lblretCronogramaPData2.Left = Me.retCronogramaP.Left + Me.retCronogramaP.Width + 100
    Me.lblretCronogramaRData1.Left = Me.retCronogramaR.Left - 1000
    Me.lblretCronogramaRData2.Left = Me.retCronogramaR.Left + Me.retCronogramaR.Width + 100
    
    If dDataC > CDate(Me.PFECH) Then
        Me.lblCronogramaR.ForeColor = 255       'Vermelho
        Me.lblCronogramaR.Caption = "Previsão excedida em " + CStr(DateDiff("d", Me.PFECH, dDataC)) + " dia(s)"
    Else
        Me.lblCronogramaR.ForeColor = 16711680  'Azul
        
        If IsNull(Me.FECHA) Then
            Me.lblCronogramaR.Caption = "Resta(m)-lhe " + CStr(DateDiff("d", dDataC, Me.PFECH)) + " dia(s)"
        Else
            Me.lblCronogramaR.Caption = "ODS finalizada dentro da previsão"
        End If
    End If
    
    If frmOdsVisual.edProcura <> CStr(cAoe) Then
        frmOdsVisual.edProcura.SetFocus
        frmOdsVisual.edProcura.Text = CStr(cAoe)
    End If
    
    CalculaRet cAoe, 1
     
AcertaCab_Exit:
    Exit Sub

AcertaCab_Err:
    MsgBox Err.Description
    Resume AcertaCab_Exit
    
End Sub

Sub InibeRetang()
    Dim ctl As Control
    Dim sClassType As String
    
    For Each ctl In Me.Controls
        With ctl
            sClassType = TypeName(ctl)
            
            If (sClassType = "Label" And Mid(ctl.Name, 1, 10) = "lblretAtiv") Or _
               (sClassType = "Label" And Mid(ctl.Name, 1, 11) = "lblErroAtiv") Or _
               (sClassType = "Shape" And _
               (Mid(ctl.Name, 1, 7) = "retAtiv") Or Mid(ctl.Name, 1, 13) = "retCronograma") Then
               ctl.Visible = False
            End If
        End With
    Next ctl
End Sub

Sub InibeRetang2()
    Dim ctl As Control
    Dim sClassType As String
    
    For Each ctl In Me.Controls
        With ctl
            sClassType = TypeName(ctl)
            
            If (sClassType = "Label" And Mid(ctl.Name, 1, 10) = "lblretAtiv") Or _
               (sClassType = "Label" And Mid(ctl.Name, 1, 11) = "lblErroAtiv") Or _
               (sClassType = "Shape" And _
               (Mid(ctl.Name, 1, 7) = "retAtiv")) Then
                ctl.Visible = False
            End If
        End With
    Next ctl
End Sub

Function AcertaRetang(Nome As String, DATAI, DATAF, DATAPC As Date, MudaCor As Boolean) As Boolean
    Dim ctl As Control
    Dim sClassType As String
    Dim lblEmQuestao1 As Label
    Dim lblEmQuestao2 As Label
    Dim retEmQuestao As Shape
    Dim lExisteCtl As Boolean
    Dim nPosicao As Variant
    Dim nDifDiasPosicao As Integer
    Dim nEsquerda As Integer
    Dim nTamanhoBase As Integer
    Dim nTamanho As Integer
    Dim cFrase As String
    
On Error GoTo AcertaRetang_Err

    lExisteCtl = False
    
    For Each ctl In Me.Controls
        With ctl
            sClassType = TypeName(ctl)
            
            If (sClassType = "Label" And InStr(UCase(ctl.Name), UCase("lbl" & Nome)) > 0) Or _
               (sClassType = "Shape" And UCase(ctl.Name) = UCase(Nome)) Then
                lExisteCtl = True
                If sClassType = "Label" And UCase(ctl.Name) = UCase("lbl" & Nome & "Data1") Then
                    Set lblEmQuestao1 = ctl
                End If
                If sClassType = "Label" And UCase(ctl.Name) = UCase("lbl" & Nome & "Data2") Then
                    Set lblEmQuestao2 = ctl
                End If
                If sClassType = "Shape" Then
                    Set retEmQuestao = ctl
                End If
                ctl.Visible = True
            End If
        End With
    Next ctl
    
    If Not lExisteCtl Then
        MsgBox "Desculpe-me mas, não encontrei o controle " & Nome
        Exit Function
    End If
    
    'Análise das atividades
    
    nDifDiasAtiv = DateDiff("d", DATAI, DATAF)
    
    If nDifDiasAtiv < 1 Then
        nDifDiasAtiv = 1
    End If
    
    If MudaCor Then
        If (Me.cmbTamanho <> "50%") And (Me.cmbTamanho <> "0%") Then
            cFrase = "Real.  " & FormataData(DATAI)
        Else
            cFrase = "           Real."
        End If
        
        If CDate(DATAI) > Date Then
            nTamanho = 0
        Else
            nTamanho = Int(nDifDiasAtiv * (nTamanhoCron / nDifDiasCron))
        End If
        If DATAF > DATAPC Then
            retEmQuestao.FillColor = 255        'Vermelho
        Else
            retEmQuestao.FillColor = 16711680   'Azul
        End If
    Else
        If (Me.cmbTamanho <> "50%") And (Me.cmbTamanho <> "0%") Then
            cFrase = "Prev.  " & FormataData(DATAI)
        Else
            cFrase = "           Prev."
        End If
        
        nTamanho = Int(nDifDiasAtiv * (nTamanhoCron / nDifDiasCron))
    End If
    
    If nTamanho > nTamanhoCron Then
        'MsgBox "Desculpe-me, encontrei um erro inesperado"
        AcertaRetang = False
        Exit Function
    End If
    
    retEmQuestao.Width = nTamanho
    
    nDifDiasPosicao = DateDiff("d", Me.PInicio, DATAI)
    
    If nDifDiasPosicao < 1 Then
        nDifDiasPosicao = 0
    End If
    
    If retEmQuestao.Name = "retCli" Then
        If (Me.cmbTamanho <> "50%") And (Me.cmbTamanho <> "0%") Then
            cFrase = "Clien.  " & FormataData(DATAI)
        Else
            cFrase = "           Clien."
        End If
        nEsquerda = Me.retBase.Left
    Else
        nEsquerda = Me.retCronogramaP.Left
    End If
    
    nPosicao = nEsquerda + (nDifDiasPosicao * (nTamanhoCron / nDifDiasCron))
    
    If nPosicao + nTamanho > Me.retBase.Left + Me.retBase.Width Then
        nPosicao = Me.retBase.Left + Me.retBase.Width - nTamanho
    End If
    
    lblEmQuestao1.Caption = cFrase
    lblEmQuestao1.Left = nPosicao - 1000
    retEmQuestao.Left = nPosicao
    
    If (Me.cmbTamanho <> "50%") And (Me.cmbTamanho <> "0%") Then
        lblEmQuestao2.Caption = FormataData(DATAF)
        lblEmQuestao2.Left = nPosicao + 100 + retEmQuestao.Width
    Else
        lblEmQuestao2.Caption = ""
    End If
    
    AcertaRetang = True
AcertaRetang_Exit:
    Exit Function

AcertaRetang_Err:
    'MsgBox Err.Description
    Resume AcertaRetang_Exit
End Function

Function FormataData(Data) As String
On Error GoTo Err_FormataData_Click
    If Not IsNull(Data) Then
        FormataData = CStr(Day(Data)) & "/" & CStr(Month(Data)) & "/" & Mid(CStr(Year(Data)), 3, 2)
    End If
Exit_FormataData_Click:
    Exit Function

Err_FormataData_Click:
    MsgBox Err.Description
    Resume Exit_FormataData_Click
    
End Function


Sub CalculaRet(cAoe As String, nAtividade As Integer)
    Dim rstPROVIDENCIAS As New ADODB.Recordset
    Dim cNome As String
    Dim cAtivEmQuestao As String
    Dim cNivel As String
    Dim dDataI As Date
    Dim dDataPC As Date
    Dim dDataC As Date
    Dim DATAI As Date
    Dim DATAPT As Date
    Dim DATAT As Date
    Dim DATAIM As Date
    Dim DATAPTM As Date
    Dim DATATM As Date
    Dim nContAtiv As Integer
    Dim nContAtivProv As Integer
    Dim nIncremento As Integer
    Dim nMaxAtiv As Integer
    Dim lErro As Boolean
    Dim lSubAtiv As Boolean
    Dim ctl As Control
    Dim sClassType As String
    
On Error GoTo CalculaRet_Err

    cAtivEmQuestao = AdoItens.Recordset.AbsolutePosition
    cAtivEmQuestao = dgItens.Row + 1
    cNivel = dgSubAtiv.Row + 1
    
    nContAtiv = 1
    nContAtivProv = 1
    lTemAtivEmBranco = False
    
    'As linhas abaixo det. se as datas são compatíveis entre si para gerarem o cronograma
    'se houver erro, existe uma saída do prg
    
    If chkSubAtiv.Value = 1 Then
        'Neste caso eu tenho que colocar a sub-atividade em destaque e analisar a
        'sub-atividade abaixo dela
        
        lSubAtiv = True
        nMaxAtiv = 7
        nIncremento = 1
   
        If chkSubAtiv.Value = 1 Then
            DATAI = Me.InicioAnt
            DATAPT = Me.TerminoAnt
            
            If Not IsNull(Me.ConcAnt) Then
                DATAT = Me.ConcAnt
            Else
                DATAT = Null
            End If
                    
            DATAIM = Testa1Data(Me.CabecDATASOLIC, False)
            DATAPTM = Testa1Data(Me.CabecDATAPN, False)
            DATATM = Testa1Data(Me.CabecCONCLUÍDO, False)
        Else
            nMaxAtiv = 8
            nIncremento = 0
        
            'Aqui é necessária esta repetição devido ao cálculo da atividade em questão
            DATAI = Me.PInicio
            DATAPT = Me.PFECH
            
            If Not IsNull([FECHA]) Then
                DATAT = [FECHA]
            Else
                DATAT = Null
            End If
                    
            DATAIM = Testa1Data(Me.DATA_SOLICRef, False)
            DATAPTM = Testa1Data(Me.DATA_PNRef, False)
            DATATM = Testa1Data(Me.CONCLUIDORef, False)
        End If
        
        If Not TestaDatas(DATAI, DATAPT, DATAT, DATAIM, DATAPTM, DATATM) Then
            lblErroAtiv1.Visible = True
            lErro = True
            Exit Sub
        End If
        
        If Me.CabecSUBATIVIDADE.Visible Then
            'Agora a análise da sub-sub-atividade tendo como base a sub-atividade em questão
            DATAI = Me.CabecDATASOLIC
            DATAPT = Me.CabecDATAPN
            
            'Aqui é diferente...
            DATAT = Testa1Data(Me.CabecCONCLUÍDO, True)
        Else
            'Agora a análise da sub-atividade tendo como base a atividade em questão
            DATAI = Me.DATA_SOLICRef
            DATAPT = Me.DATA_PNRef
            
            'Aqui é diferente...
            DATAT = Testa1Data(Me.CONCLUIDORef, True)
        End If
        
        AcertaRetang "retAtiv1P", DATAI, DATAPT, DATAPT, False
        AcertaRetang "retAtiv1R", DATAI, DATAT, DATAPT, True
        
        'Necessária a repetição devido a servir de base para as sub-atividades
        DATAT = Testa1Data(Me.CONCLUIDORef, False)
    Else
        DATAI = Testa1Data(PInicio, False)
        DATAPT = Testa1Data(Me.PFECH, False)
        DATAT = Testa1Data(Me.FECHA, False)
    End If
    
    If lSubAtiv Then
        rstPROVIDENCIAS.Open "SELECT * " & _
            "FROM SUBATIV WHERE (SUBATIV.AOE = '" & cAoe & "' AND (CStr(SUBATIV.ATIVIDADE) = '" & cAtivEmQuestao & "') AND (SUBATIV.NIVEL = '" & cNivel & "')) ORDER BY ATIVIDADE,SUBATIVIDADE", Cnn, adOpenKeyset, adLockPessimistic
    Else
        rstPROVIDENCIAS.Open "SELECT * " & _
            "FROM PROVIDÊNCIAS WHERE (PROVIDÊNCIAS.AOE = '" & cAoe & "') ORDER BY ATIVIDADE", Cnn, adOpenKeyset, adLockPessimistic
    End If
    
    If rstPROVIDENCIAS.RecordCount > 0 Then
        rstPROVIDENCIAS.MoveLast
        rstPROVIDENCIAS.MoveFirst
    Else
        Exit Sub
    End If
    
    While Not rstPROVIDENCIAS.EOF And (nContAtiv <= nMaxAtiv)
        lErro = False
        
        If nContAtivProv >= nAtividade Then
            'Testo as datas, caso sejam nulas, a função retornará um aviso
            DATAIM = Testa1Data(rstPROVIDENCIAS![DATA SOLIC], False)
            DATAPTM = Testa1Data(rstPROVIDENCIAS![DATA PN], False)
            DATATM = Testa1Data(rstPROVIDENCIAS![CONCLUÍDO], False)
            
            If Not TestaDatas(DATAI, DATAPT, DATAT, DATAIM, DATAPTM, DATATM) Then
                lErro = True
            Else
                dDataI = rstPROVIDENCIAS![DATA SOLIC]
                dDataPC = rstPROVIDENCIAS![DATA PN]
            
                'A data de conclusão é especial então...
                If Not IsNull(rstPROVIDENCIAS![CONCLUÍDO]) Then
                    If rstPROVIDENCIAS![CONCLUÍDO] <= Date Then
                        dDataC = rstPROVIDENCIAS![CONCLUÍDO]
                    End If
                Else
                    lTemAtivEmBranco = True
                    
                    If Date >= dDataI Then
                        dDataC = Date
                    Else
                        dDataC = dDataI
                    End If
                End If
                
                cNome = "retAtiv" & CStr(nContAtiv + nIncremento) & "P"
                AcertaRetang cNome, dDataI, dDataPC, dDataPC, False
                cNome = "retAtiv" & CStr(nContAtiv + nIncremento) & "R"
                AcertaRetang cNome, dDataI, dDataC, dDataPC, True
            End If
            
            For Each ctl In Controls
                With ctl
                    If (sClassType = "Rectangle" And Mid(ctl.Name, 1, 7) = "retAtiv" And _
                        Mid(ctl.Name, 8, 1) = CStr(nContAtiv + nIncremento)) Then
                        ctl.Visible = Not lErro
                    End If
                    
                    If (sClassType = "Label" And ctl.Name = "lblErroAtiv" & CStr(nContAtiv + nIncremento)) Then
                        If lSubAtiv Then
                            ctl.Caption = "Erro nesta Sub-Atividade"
                        Else
                            ctl.Caption = "Erro nesta Atividade"
                        End If
                        ctl.Visible = lErro
                        
                        'Só dá certo o exit aqui pq eu criei este controle depois do retângulo
                        Exit For
                    End If
                End With
            Next ctl
            
            nContAtiv = nContAtiv + 1
        End If
        
        nContAtivProv = nContAtivProv + 1
        rstPROVIDENCIAS.MoveNext
    Wend
    
    rstPROVIDENCIAS.Close
CalculaRet_Exit:
    Exit Sub

CalculaRet_Err:
    lErro = True
    MsgBox Err.Description
    Resume CalculaRet_Exit
End Sub

Private Sub Form_Activate()
    Me.Left = frmOdsVisual.Left + 150
    Me.Top = frmOdsVisual.Top + 1200
    
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case vbKeyEscape
            frmOdsVisual.SSTab1.Tab = 0
            'Unload Me
                
    End Select
End Sub

Private Sub Form_Load()
    Dim cSql As String
    
    Screen.MousePointer = vbHourglass 'vbDefault vbHourglass
    
    'Acerto o Planejamento
    AdoItens.ConnectionString = cStringConnect
    cSql = "SELECT TEMSUBATIV, ATIVIDADE,[PROV NECES], [RESP PN], [DATA SOLIC], [DATA PN], DURACAO, OBSERVAÇÃO from PROVIDÊNCIAS WHERE AOE=" & cAoe & " Order by ATIVIDADE"
    AdoItens.RecordSource = cSql
    AdoItens.Refresh

    AdoItensAtiv.ConnectionString = cStringConnect
    cSql = "SELECT AOE, ATIVIDADE, [RESP PN], [DATA SOLIC], [DATA PN], CONCLUÍDO, OBSERVAÇÃO, [PROV NECES], SUBATIVIDADE, NIVEL, DEPENDENTE, TEMSUBATIV, DURACAO FROM SUBATIV ORDER BY AOE, ATIVIDADE, SUBATIVIDADE, DEPENDENTE;"
    AdoItensAtiv.RecordSource = cSql
    AdoItensAtiv.Refresh
    
    Me.Left = frmOdsVisual.Left + 150
    Me.Top = frmOdsVisual.Top + 1200
    
    cSql = "AOE = " & cAoe
    DE.rsAOE.Filter = cSql
    'Acerto os retângulos do cabeçalho da ODS
    AcertaCab
    
    Screen.MousePointer = vbDefault 'vbDefault vbHourglass
End Sub

