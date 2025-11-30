VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmPesqEquipamentoLt 
   Caption         =   "Equipamentos"
   ClientHeight    =   7425
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10875
   Icon            =   "PesquisaEquipamentoLt.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7425
   ScaleWidth      =   10875
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton btnVisualizar 
      Height          =   600
      Left            =   4537
      Picture         =   "PesquisaEquipamentoLt.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Visualiza"
      Top             =   6600
      Width           =   600
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   225
      Left            =   240
      TabIndex        =   3
      Top             =   6105
      Visible         =   0   'False
      Width           =   10440
      _ExtentX        =   18415
      _ExtentY        =   397
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton btnSair 
      Height          =   600
      Left            =   5737
      Picture         =   "PesquisaEquipamentoLt.frx":0A3C
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Cancela"
      Top             =   6600
      Width           =   600
   End
   Begin VB.CommandButton btnOk 
      Height          =   600
      Left            =   5130
      Picture         =   "PesquisaEquipamentoLt.frx":0B3E
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Sai salvando"
      Top             =   6600
      Width           =   600
   End
   Begin MSComctlLib.TreeView trvData 
      Height          =   6045
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   10663
      _Version        =   393217
      Indentation     =   882
      LabelEdit       =   1
      Sorted          =   -1  'True
      Style           =   7
      FullRowSelect   =   -1  'True
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Label1 
      Caption         =   "Aguarde. Carregando lista de equipamentos..."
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
      Left            =   315
      TabIndex        =   4
      Top             =   6300
      Visible         =   0   'False
      Width           =   5055
   End
End
Attribute VB_Name = "frmPesqEquipamentoLt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rs As New ADODB.Recordset
Dim texto_registro As String
Dim nivel1()
Dim nivel2()
Dim nivel3()
Dim nivel4()
Dim nivel5()
Dim nivel6()
Dim nivel7()
Dim nivel8()
Dim nivel9()

Private Sub btnOk_Click()
On Error GoTo Errado
Dim strUnidade As String

'Trata unidade para colocar no formulário
    Select Case Mid(trvData.SelectedItem.Tag, 8, 2)
        Case Is = "01"
            If Val(Mid(trvData.SelectedItem.Tag, 11, 3)) = 0 Then
                strUnidade = "G"
            ElseIf Val(Mid(trvData.SelectedItem.Tag, 11, 3)) > 30 Then
                Select Case Val(Mid(trvData.SelectedItem.Tag, 11, 3))
                    Case Is = 112
                        strUnidade = "1 e 2"
                    Case Is = 134
                        strUnidade = "3 e 4"
                    Case Is = 214
                        strUnidade = "1 a 4"
                End Select
            Else
                strUnidade = Val(Mid(trvData.SelectedItem.Tag, 11, 3))
            End If
        Case Is = "02"
            strUnidade = "CRM(UTP)"
        Case Is = "03"
            strUnidade = "ET0"
        Case Is = "04"
            strUnidade = "Screen"
        Case Is = "05"
            strUnidade = "Torre Resfriamento"
        Case Is = "06"
            strUnidade = "ETA"
        Case Is = "07"
            strUnidade = "ETA-Torre"
        Case Is = "08"
            strUnidade = "Canal de Descarga"
        Case Is = "09"
            strUnidade = "Laboratorio"
        Case Is = "10"
            strUnidade = "Infra-Estrutura"
        Case Is = "11"
            strUnidade = "Vias de circulação"
        Case Else
            strUnidade = "Geral"
    End Select
    
'Transporta dados para o formulário de pedidos
    If IsLoaded("frmPedidosIncluirLt") Then
        frmPedidosIncluirLt.cmbUnidade.Text = strUnidade
        frmPedidosIncluirLt.txtCodEquip = trvData.SelectedItem.Tag
        frmPedidosIncluirLt.txtEquipamento = LTrim(Mid(trvData.SelectedItem.Text, 5, 100))
    End If
    
    If IsLoaded("frmPedidosAlterarLt") Then
        frmPedidosAlterarLt.cmbUnidade.Text = strUnidade
        frmPedidosAlterarLt.txtCodEquip = trvData.SelectedItem.Tag
        frmPedidosAlterarLt.txtEquipamento = LTrim(Mid(trvData.SelectedItem.Text, 5, 100))
        frmPedidosAlterarLt.btnOk.Enabled = True
    End If
       
    If IsLoaded("frmOdsVisual") Then
        With frmOdsVisual
            .txtUnidade = strUnidade
            .txtCodEquipamento = trvData.SelectedItem.Tag
            .edDescEquipamento = LTrim(Mid(trvData.SelectedItem.Text, 5, 100))
        End With
    End If
'fecha corrente formulário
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
    'Me.Hide

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro

End Sub


Private Sub btnVisualizar_Click()

    frmDetalheEquipamento.Show vbModal

End Sub

Private Sub Form_Load()
On Error GoTo Errado

    If IsLoaded("frmPedidosIncluirLt") Then Me.Caption = "Escolher equipamento"
    
    ListaTabelas

Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
Private Sub ListaTabelas()
On Error GoTo Errado
Dim rsCombo As New ADODB.Recordset
Dim strEquipamento As String

    Screen.MousePointer = vbHourglass
    ' Limpa o  TreeView.
    trvData.Nodes.Clear
    'primeiro nivel
    Set rs = New ADODB.Recordset
    
    strEquipamento = "select * from EquipamentosPiratininga where nivel=3 and codigo like '030.12.%' order by codigo"
    
'    If IsLoaded("frmPedidosIncluir") Then
'        If frmPedidosIncluir.cmbEstrutura <> "" Then
'            rsCombo.Open "select * from USINA where usina='" & frmPedidosIncluir.cmbEstrutura & "'", cnn, adOpenStatic, adLockReadOnly
'            strEquipamento = "select * from EquipamentosPiratininga where codigo='" & rsCombo(2) & "' order by codigo"
'            rsCombo.Close
'        End If
'    End If
'
'    If IsLoaded("frmPedidosAlterar") Then
'        If frmPedidosAlterar.cmbEstrutura <> "" Then
'            rsCombo.Open "select * from USINA where usina='" & frmPedidosAlterar.cmbEstrutura & "'", cnn, adOpenStatic, adLockReadOnly
'            strEquipamento = "select * from EquipamentosPiratininga where codigo='" & rsCombo(2) & "' order by codigo"
'            rsCombo.Close
'        End If
'    End If
    
    rs.Open strEquipamento, cnn, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then
        nivel1 = rs.GetRows
        rs.Close
        For cont1 = 0 To UBound(nivel1, 2)
            If Len(nivel1(0, cont1)) = 10 Then
                Set no_nivel2 = trvData.Nodes.Add(, , , Mid(nivel1(0, cont1), 8, 3) & " " & RTrim(nivel1(1, cont1)))
                no_nivel2.Tag = nivel1(0, cont1)
            End If
        Next
    End If
    
Exit_SemErro:
    Screen.MousePointer = vbDefault
    Exit Sub
Errado:
    Screen.MousePointer = vbDefault
    MsgBox Err.Description
    Resume Exit_SemErro
End Sub
Private Sub carregaNivel3(ByVal no_nivel2 As Node)
 
    ' se os registros da tabela foram carregados não faz nada
    If no_nivel2.Children > 0 Then Exit Sub
    
    Screen.MousePointer = vbHourglass
    ProgressBar1.Visible = True
    ProgressBar1.Value = 0
    
    'segundo nivel
'    If rs.State = adStateOpen Then rs.Close
'    rs.Open "SELECT * FROM EquipamentosPiratininga where nivel=2 and codigo like '" & no_nivel1.Tag & "%'order by codigo", cnn, adOpenStatic, adLockReadOnly
'    If Not rs.EOF Then
'    nivel2 = rs.GetRows

'    For Cont = 0 To UBound(nivel2, 2)
'        If Len(nivel2(0, Cont)) = 7 Then
'            texto_registro = ""
'            texto_registro = Mid(nivel2(0, Cont), 5, 3) & " " & RTrim(nivel2(1, Cont))
'            Set no_nivel2 = trvData.Nodes.Add(no_nivel1, tvwChild, , texto_registro)
'            no_nivel2.Tag = nivel2(0, Cont)
                'terceiro nivel
'                If rs.State = adStateOpen Then rs.Close
'                rs.CursorLocation = adUseClient
'                rs.Open "select * from EquipamentosPiratininga where nivel=3 and codigo like '" & no_nivel2.Tag & "%'order by codigo", cnn, adOpenStatic, adLockReadOnly
'                If Not rs.EOF Then
'                    nivel3 = rs.GetRows
'                    ProgressBar1.Max = rs.RecordCount
'                    For cont2 = 0 To UBound(nivel3, 2)
'                        ProgressBar1.Value = ProgressBar1.Value + 1
'                        If Len(nivel3(0, cont2)) = 10 Then
'                        texto_registro = ""
'                        texto_registro = Mid(nivel3(0, cont2), 8, 3) & " " & RTrim(nivel3(1, cont2))
'
'                        Set no_nivel3 = trvData.Nodes.Add(no_nivel2, tvwChild, , texto_registro)
'                        no_nivel3.Tag = nivel3(0, cont2)
                            'quarto nivel
                            If rs.State = adStateOpen Then rs.Close
                            rs.CursorLocation = adUseClient
                            rs.Open "select * from EquipamentosPiratininga where nivel=4 and codigo like '" & no_nivel2.Tag & "%'order by codigo", cnn, adOpenStatic, adLockReadOnly
                            If Not rs.EOF Then
                                nivel4 = rs.GetRows
                                ProgressBar1.Max = rs.RecordCount
                                For cont3 = 0 To UBound(nivel4, 2)
                                ProgressBar1.Value = ProgressBar1.Value + 1
                                    If Len(nivel4(0, cont3)) = 14 Then
                                    texto_registro = ""
                                    texto_registro = Mid(nivel4(0, cont3), 11, 4) & " " & RTrim(nivel4(1, cont3))

                                    Set no_nivel4 = trvData.Nodes.Add(no_nivel2, tvwChild, , texto_registro)
                                    no_nivel4.Tag = nivel4(0, cont3)
                                        'quinto nivel
                                        If rs.State = adStateOpen Then rs.Close
                                        Set rs = cnn.Execute("select * from EquipamentosPiratininga where nivel=5 and codigo like '" & no_nivel4.Tag & "%' order by codigo", , adCmdText)
                                        If Not rs.EOF Then
                                            nivel5 = rs.GetRows
                                            For cont4 = 0 To UBound(nivel5, 2)
                                                If Len(nivel5(0, cont4)) = 17 Then
                                                    texto_registro = ""
                                                    texto_registro = Mid(nivel5(0, cont4), 15, 3) & " " & RTrim(nivel5(1, cont4))

                                                    ' Inclui o registro no Nó
                                                    Set no_nivel5 = trvData.Nodes.Add(no_nivel4, tvwChild, , texto_registro)
                                                    no_nivel5.Tag = nivel5(0, cont4)
                                                         'sexto nivel
                                                         If rs.State = adStateOpen Then rs.Close
                                                         Set rs = cnn.Execute("select * from EquipamentosPiratininga where nivel=6 and codigo like '" & no_nivel5.Tag & "%' order by codigo", , adCmdText)
                                                         If Not rs.EOF Then
                                                             nivel6 = rs.GetRows
                                                             For cont6 = 0 To UBound(nivel6, 2)
                                                                 If Len(nivel6(0, cont6)) = 20 Then
                                                                     texto_registro = ""
                                                                     texto_registro = Mid(nivel6(0, cont6), 18, 3) & " " & RTrim(nivel6(1, cont6))

                                                                     ' Inclui o registro no Nó
                                                                     Set no_nivel6 = trvData.Nodes.Add(no_nivel5, tvwChild, , texto_registro)
                                                                     no_nivel6.Tag = nivel6(0, cont6)
                                                                         'setimo nivel
                                                                         If rs.State = adStateOpen Then rs.Close
                                                                         Set rs = cnn.Execute("select * from EquipamentosPiratininga where nivel=7 and codigo like '" & no_nivel6.Tag & "%'order by codigo", , adCmdText)
                                                                         If Not rs.EOF Then
                                                                             nivel7 = rs.GetRows
                                                                             For cont7 = 0 To UBound(nivel7, 2)
                                                                                 If Len(nivel7(0, cont7)) = 23 Then
                                                                                     texto_registro = ""
                                                                                     texto_registro = Mid(nivel7(0, cont7), 21, 3) & " " & RTrim(nivel7(1, cont7))

                                                                                     ' Inclui o registro no Nó
                                                                                     Set no_nivel7 = trvData.Nodes.Add(no_nivel6, tvwChild, , texto_registro)
                                                                                     no_nivel7.Tag = nivel7(0, cont7)
                                                                                        'oitavo nivel
                                                                                        If rs.State = adStateOpen Then rs.Close
                                                                                        Set rs = cnn.Execute("select * from EquipamentosPiratininga where nivel=8 and codigo like '" & no_nivel7.Tag & "%'order by codigo", , adCmdText)
                                                                                        If Not rs.EOF Then
                                                                                            nivel8 = rs.GetRows
                                                                                            For cont8 = 0 To UBound(nivel8, 2)
                                                                                                If Len(nivel8(0, cont8)) = 26 Then
                                                                                                    texto_registro = ""
                                                                                                    texto_registro = Mid(nivel8(0, cont8), 24, 3) & " " & RTrim(nivel8(1, cont8))
                                                                                                    ' Inclui o registro no Nó
                                                                                                    Set no_nivel8 = trvData.Nodes.Add(no_nivel7, tvwChild, , texto_registro)
                                                                                                    no_nivel8.Tag = nivel8(0, cont8)
                                                                                                        'nono nivel
                                                                                                        If rs.State = adStateOpen Then rs.Close
                                                                                                        Set rs = cnn.Execute("select * from EquipamentosPiratininga where nivel=9 and codigo like '" & no_nivel8.Tag & "%'order by codigo", , adCmdText)
                                                                                                        If Not rs.EOF Then
                                                                                                            nivel9 = rs.GetRows
                                                                                                            For cont9 = 0 To UBound(nivel9, 2)
                                                                                                                If Len(nivel9(0, cont9)) = 29 Then
                                                                                                                    texto_registro = ""
                                                                                                                    texto_registro = Mid(nivel9(0, cont9), 27, 3) & " " & RTrim(nivel9(1, cont9))
                                                                                                                    ' Inclui o registro no Nó
                                                                                                                    Set no_nivel9 = trvData.Nodes.Add(no_nivel8, tvwChild, , texto_registro)
                                                                                                                    no_nivel9.Tag = nivel9(0, cont9)
                                                                                                                End If
                                                                                                            Next
                                                                                                        End If
                                                                                                        'fim do nono nivel
                                                                                                End If
                                                                                            Next
                                                                                        End If
                                                                                        'fim do oitavo nivel
                                                                                 End If
                                                                             Next
                                                                         End If
                                                                        'fim do setimo nivel
                                                                 End If
                                                             Next
                                                         End If
                                                        'fim do sexto nivel
                                                End If
                                            Next
                                        End If
                                        'fim do quinto nivel
                                    End If
                                Next
                            End If
                            'fim do quarto nivel
'                        End If
'                    Next
'                End If
                'fim do terceiro nivel
'        End If
'    Next
    'fim do segundo nivel
'    End If
'    End If
    ProgressBar1.Visible = False
    Screen.MousePointer = vbDefault
    Beep
End Sub

Private Sub trvData_NodeClick(ByVal Node As MSComctlLib.Node)
On Error GoTo Errado
    
    Label1.Visible = True
        
    Screen.MousePointer = vbHourglass
    
    If (Len(Node.Tag) = 10) Then carregaNivel3 Node
    
    Screen.MousePointer = vbDefault
    Label1.Visible = False
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
