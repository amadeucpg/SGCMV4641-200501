VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmPesqEquipamento 
   Caption         =   "Equipamentos"
   ClientHeight    =   7365
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11295
   Icon            =   "PesquisaEquipamento.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7365
   ScaleWidth      =   11295
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   195
      Left            =   8280
      TabIndex        =   6
      Top             =   6720
      Width           =   495
   End
   Begin VB.CommandButton btnVisualizar 
      Height          =   600
      Left            =   4747
      Picture         =   "PesquisaEquipamento.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Visualiza"
      Top             =   6600
      Width           =   600
   End
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   225
      Left            =   315
      TabIndex        =   3
      Top             =   5985
      Visible         =   0   'False
      Width           =   10680
      _ExtentX        =   18838
      _ExtentY        =   397
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton btnSair 
      Height          =   600
      Left            =   5947
      Picture         =   "PesquisaEquipamento.frx":0A3C
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Cancela"
      Top             =   6600
      Width           =   600
   End
   Begin VB.CommandButton btnOk 
      Height          =   600
      Left            =   5347
      Picture         =   "PesquisaEquipamento.frx":0B3E
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Sai salvando"
      Top             =   6600
      Width           =   600
   End
   Begin MSComctlLib.TreeView trvData 
      Height          =   6045
      Left            =   315
      TabIndex        =   0
      Top             =   210
      Width           =   10695
      _ExtentX        =   18865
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
Attribute VB_Name = "frmPesqEquipamento"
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

    If Mid(trvData.SelectedItem.Tag, 1, 3) = "011" Then 'Henry borden tratamento diferente
        strUnidade = UnidadeHB(Mid(trvData.SelectedItem.Tag, 11, 3))
    Else
        If Val(Mid(trvData.SelectedItem.Tag, 11, 3)) = 0 Then
            strUnidade = "G"
        ElseIf Val(Mid(trvData.SelectedItem.Tag, 11, 3)) > 30 Then
            strUnidade = "G"
        Else
            strUnidade = Val(Mid(trvData.SelectedItem.Tag, 11, 3))
        End If
    End If

    If IsLoaded("frmPedidosIncluir") Then
        frmPedidosIncluir.cmbUnidade.Text = strUnidade
        frmPedidosIncluir.txtCodEquip = trvData.SelectedItem.Tag
        frmPedidosIncluir.txtEquipamento = LTrim(DescreveEquipamento(trvData.SelectedItem.Tag))
    End If
    
    If IsLoaded("frmPedidosAlterar") Then
        frmPedidosAlterar.cmbUnidade.Text = strUnidade
        frmPedidosAlterar.txtCodEquip = trvData.SelectedItem.Tag
        frmPedidosAlterar.txtEquipamento = LTrim(DescreveEquipamento(trvData.SelectedItem.Tag))
        frmPedidosAlterar.btnOk.Enabled = True
    End If
    
    If IsLoaded("frmOdsVisual") Then
        frmOdsVisual.txtUnidade.Text = strUnidade
        frmOdsVisual.txtCodEquipamento = trvData.SelectedItem.Tag
        frmOdsVisual.edDescEquipamento = LTrim(DescreveEquipamento(trvData.SelectedItem.Tag))
    End If
    If IsLoaded("frmPreventivasCadastro") Then
        frmPreventivasCadastro.txtUnidade.Text = strUnidade
        frmPreventivasCadastro.txtCodEquip = trvData.SelectedItem.Tag
        frmPreventivasCadastro.txtEquipamento = LTrim(DescreveEquipamento(trvData.SelectedItem.Tag))
    End If
    
    Me.Hide
    'If Not IsLoaded("frmPreventivasCadastro") Then Unload Me
    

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

    frmDetalheEquipamentoOds.Show vbModal

End Sub

Private Sub Command1_Click()

frmDetalheEquipamentoVisual.Show vbModal, Me

End Sub

Private Sub Form_Load()
On Error GoTo Errado

    'If IsLoaded("frmPedidosIncluir") Then Me.Caption = "Escolher equipamento"
    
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
    
    strEquipamento = "select * from geral where nivel=1 order by codigo"
    
    If IsLoaded("frmPedidosIncluir") Then
        If frmPedidosIncluir.cmbEstrutura <> "" Then
            rsCombo.Open "select * from USINA where usina='" & frmPedidosIncluir.cmbEstrutura & "'", cnn, adOpenStatic, adLockReadOnly
            strEquipamento = "select * from geral where codigo='" & rsCombo(2) & "' order by codigo"
            rsCombo.Close
        End If
    End If
    
    If IsLoaded("frmPedidosAlterar") Then
        If frmPedidosAlterar.cmbEstrutura <> "" Then
            rsCombo.Open "select * from USINA where usina='" & frmPedidosAlterar.cmbEstrutura & "'", cnn, adOpenStatic, adLockReadOnly
            strEquipamento = "select * from geral where codigo='" & rsCombo(2) & "' order by codigo"
            rsCombo.Close
        End If
    End If
     If IsLoaded("frmOdsVisual") Then
        If frmOdsVisual.cmbEstrutura <> "" Then
            rsCombo.Open "select * from USINA where usina='" & frmOdsVisual.cmbEstrutura & "'", cnn, adOpenStatic, adLockReadOnly
            strEquipamento = "select * from geral where codigo='" & rsCombo(2) & "' order by codigo"
            rsCombo.Close
        End If
    End If
   
    rs.Open strEquipamento, cnn, adOpenStatic, adLockReadOnly
    
    If Not rs.EOF Then
        nivel1 = rs.GetRows
        rs.Close
        For cont1 = 0 To UBound(nivel1, 2)
            If Len(nivel1(0, cont1)) = 4 Then
                Set no_nivel1 = trvData.Nodes.Add(, , , Mid(nivel1(0, cont1), 1, 4) & " " & nivel1(1, cont1))
                no_nivel1.Tag = nivel1(0, cont1)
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
Private Sub carregaNivel3(ByVal no_nivel1 As Node)
 
    ' se os registros da tabela foram carregados não faz nada
    If no_nivel1.Children > 0 Then Exit Sub
    
    Screen.MousePointer = vbHourglass
    ProgressBar1.Visible = True
    ProgressBar1.Value = 0
    
    'segundo nivel
    'rs.CursorLocation = adUseClient
    If rs.State = adStateOpen Then rs.Close
    rs.Open "SELECT * FROM geral where nivel=2 and codigo like '" & no_nivel1.Tag & "%'order by codigo", cnn, adOpenStatic, adLockReadOnly
    If Not rs.EOF Then
    nivel2 = rs.GetRows
    ProgressBar1.Max = rs.RecordCount

    For Cont = 0 To UBound(nivel2, 2)
     ProgressBar1.Value = ProgressBar1.Value + 1
        If Len(nivel2(0, Cont)) = 7 Then
            texto_registro = ""
            texto_registro = Mid(nivel2(0, Cont), 5, 3) & " " & nivel2(1, Cont)
            Set no_nivel2 = trvData.Nodes.Add(no_nivel1, tvwChild, , texto_registro)
            no_nivel2.Tag = nivel2(0, Cont)
                'terceiro nivel
                If rs.State = adStateOpen Then rs.Close
                Set rs = cnn.Execute("select * from geral where nivel=3 and codigo like '" & no_nivel2.Tag & "%'order by codigo", , adCmdText)
                If Not rs.EOF Then
                    nivel3 = rs.GetRows
                    For cont2 = 0 To UBound(nivel3, 2)
                        If Len(nivel3(0, cont2)) = 10 Then
                        texto_registro = ""
                        texto_registro = Mid(nivel3(0, cont2), 8, 3) & " " & nivel3(1, cont2)

                        Set no_nivel3 = trvData.Nodes.Add(no_nivel2, tvwChild, , texto_registro)
                        no_nivel3.Tag = nivel3(0, cont2)
                            'quarto nivel
                            If rs.State = adStateOpen Then rs.Close
                            Set rs = cnn.Execute("select * from geral where nivel=4 and codigo like '" & no_nivel3.Tag & "%'order by codigo", , adCmdText)
                            If Not rs.EOF Then
                                nivel4 = rs.GetRows
                                For cont3 = 0 To UBound(nivel4, 2)
                                    If Len(nivel4(0, cont3)) = 14 Then
                                    texto_registro = ""
                                    texto_registro = Mid(nivel4(0, cont3), 11, 4) & " " & nivel4(1, cont3)

                                    Set no_nivel4 = trvData.Nodes.Add(no_nivel3, tvwChild, , texto_registro)
                                    no_nivel4.Tag = nivel4(0, cont3)
                                        'quinto nivel
                                        If rs.State = adStateOpen Then rs.Close
                                        Set rs = cnn.Execute("select * from geral where nivel=5 and codigo like '" & no_nivel4.Tag & "%' order by codigo", , adCmdText)
                                        If Not rs.EOF Then
                                            nivel5 = rs.GetRows
                                            For cont4 = 0 To UBound(nivel5, 2)
                                                If Len(nivel5(0, cont4)) = 17 Then
                                                    texto_registro = ""
                                                    texto_registro = Mid(nivel5(0, cont4), 15, 3) & " " & nivel5(1, cont4)

                                                    ' Inclui o registro no Nó
                                                    Set no_nivel5 = trvData.Nodes.Add(no_nivel4, tvwChild, , texto_registro)
                                                    no_nivel5.Tag = nivel5(0, cont4)
                                                         'sexto nivel
                                                         If rs.State = adStateOpen Then rs.Close
                                                         Set rs = cnn.Execute("select * from geral where nivel=6 and codigo like '" & no_nivel5.Tag & "%' order by codigo", , adCmdText)
                                                         If Not rs.EOF Then
                                                             nivel6 = rs.GetRows
                                                             For cont6 = 0 To UBound(nivel6, 2)
                                                                 If Len(nivel6(0, cont6)) = 20 Then
                                                                     texto_registro = ""
                                                                     texto_registro = Mid(nivel6(0, cont6), 18, 3) & " " & nivel6(1, cont6)

                                                                     ' Inclui o registro no Nó
                                                                     Set no_nivel6 = trvData.Nodes.Add(no_nivel5, tvwChild, , texto_registro)
                                                                     no_nivel6.Tag = nivel6(0, cont6)
                                                                         'setimo nivel
                                                                         If rs.State = adStateOpen Then rs.Close
                                                                         Set rs = cnn.Execute("select * from geral where nivel=7 and codigo like '" & no_nivel6.Tag & "%'order by codigo", , adCmdText)
                                                                         If Not rs.EOF Then
                                                                             nivel7 = rs.GetRows
                                                                             For cont7 = 0 To UBound(nivel7, 2)
                                                                                 If Len(nivel7(0, cont7)) = 23 Then
                                                                                     texto_registro = ""
                                                                                     texto_registro = Mid(nivel7(0, cont7), 21, 3) & " " & nivel7(1, cont7)

                                                                                     ' Inclui o registro no Nó
                                                                                     Set no_nivel7 = trvData.Nodes.Add(no_nivel6, tvwChild, , texto_registro)
                                                                                     no_nivel7.Tag = nivel7(0, cont7)
                                                                                        'oitavo nivel
                                                                                        If rs.State = adStateOpen Then rs.Close
                                                                                        Set rs = cnn.Execute("select * from geral where nivel =8 and codigo like '" & no_nivel7.Tag & "%'order by codigo", , adCmdText)
                                                                                        If Not rs.EOF Then
                                                                                            nivel8 = rs.GetRows
                                                                                            For cont8 = 0 To UBound(nivel8, 2)
                                                                                                If Len(nivel8(0, cont8)) = 26 Then
                                                                                                    texto_registro = ""
                                                                                                    texto_registro = Mid(nivel8(0, cont8), 24, 3) & " " & nivel8(1, cont8)
                                                                                                    ' Inclui o registro no Nó
                                                                                                    Set no_nivel8 = trvData.Nodes.Add(no_nivel7, tvwChild, , texto_registro)
                                                                                                    no_nivel8.Tag = nivel8(0, cont8)
                                                                                                        'nono nivel
                                                                                                        If rs.State = adStateOpen Then rs.Close
                                                                                                        Set rs = cnn.Execute("select * from geral where nivel=9 and codigo like '" & no_nivel8.Tag & "%'order by codigo", , adCmdText)
                                                                                                        If Not rs.EOF Then
                                                                                                            nivel9 = rs.GetRows
                                                                                                            For cont9 = 0 To UBound(nivel9, 2)
                                                                                                                If Len(nivel9(0, cont9)) = 29 Then
                                                                                                                    texto_registro = ""
                                                                                                                    texto_registro = Mid(nivel9(0, cont9), 27, 3) & " " & nivel9(1, cont9) '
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
                        End If
                    Next
                End If
                'fim do terceiro nivel
        End If
    Next
    'fim do segundo nivel
    End If
    ProgressBar1.Visible = False
    Screen.MousePointer = vbDefault
    Beep
End Sub

Private Sub trvData_NodeClick(ByVal Node As MSComctlLib.Node)
On Error GoTo Errado
    
    Label1.Visible = True
        
    Screen.MousePointer = vbHourglass
    
    If (Len(Node.Tag) = 4) Then carregaNivel3 Node
    
    Screen.MousePointer = vbDefault
    Label1.Visible = False
    
Exit_SemErro:
    Exit Sub
Errado:
    MsgBox Err.Description
    Resume Exit_SemErro
    
End Sub
