VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FormClientes 
   Caption         =   "Cadastro de Clientes"
   ClientHeight    =   9254.001
   ClientLeft      =   91
   ClientTop       =   406
   ClientWidth     =   9345.001
   OleObjectBlob   =   "FormClientes.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FormClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub ConfigurarLayoutClientes()
    On Error Resume Next
    Me.Width = 476
    Me.Height = 524
    
    LblTitulo.Left = 16: LblTitulo.Top = 8: LblTitulo.Width = 436: LblTitulo.Height = 24
    
    ' Linha 1: Nome
    LblNome.Left = 16: LblNome.Top = 34: LblNome.Width = 220: LblNome.Height = 12: LblNome.Caption = "Nome / Razão Social *"
    TxtNome.Left = 16: TxtNome.Top = 46: TxtNome.Width = 436: TxtNome.Height = 20
    
    ' Linha 2: CPF | RG | Órgão Emissor | CEP
    LblCPF.Left = 16: LblCPF.Top = 72: LblCPF.Width = 140: LblCPF.Height = 12: LblCPF.Caption = "CPF / CNPJ:"
    TxtCPF.Left = 16: TxtCPF.Top = 84: TxtCPF.Width = 140: TxtCPF.Height = 20
    
    LblRG.Left = 166: LblRG.Top = 72: LblRG.Width = 108: LblRG.Height = 12: LblRG.Caption = "RG:": LblRG.ForeColor = 0: LblRG.BackStyle = 0
    TxtRG.Left = 166: TxtRG.Top = 84: TxtRG.Width = 108: TxtRG.Height = 20
    
    LblOrgaoEmissor.Left = 284: LblOrgaoEmissor.Top = 72: LblOrgaoEmissor.Width = 70: LblOrgaoEmissor.Height = 12: LblOrgaoEmissor.Caption = "Órgão Emissor:": LblOrgaoEmissor.ForeColor = 0: LblOrgaoEmissor.BackStyle = 0
    TxtOrgaoEmissor.Left = 284: TxtOrgaoEmissor.Top = 84: TxtOrgaoEmissor.Width = 70: TxtOrgaoEmissor.Height = 20
    
    LblCEP.Left = 364: LblCEP.Top = 72: LblCEP.Width = 88: LblCEP.Height = 12: LblCEP.Caption = "CEP:": LblCEP.ForeColor = 0: LblCEP.BackStyle = 0
    TxtCEP.Left = 364: TxtCEP.Top = 84: TxtCEP.Width = 88: TxtCEP.Height = 20
    
    ' Linha 3: Telefone | E-mail | Estado Civil
    LblTelefone.Left = 16: LblTelefone.Top = 110: LblTelefone.Width = 140: LblTelefone.Height = 12: LblTelefone.Caption = "Telefone / Celular:"
    TxtTelefone.Left = 16: TxtTelefone.Top = 122: TxtTelefone.Width = 140: TxtTelefone.Height = 20
    
    LblEmail.Left = 166: LblEmail.Top = 110: LblEmail.Width = 158: LblEmail.Height = 12: LblEmail.Caption = "E-mail:"
    TxtEmail.Left = 166: TxtEmail.Top = 122: TxtEmail.Width = 158: TxtEmail.Height = 20
    
    LblEstadoCivil.Left = 334: LblEstadoCivil.Top = 110: LblEstadoCivil.Width = 118: LblEstadoCivil.Height = 12: LblEstadoCivil.Caption = "Estado Civil:": LblEstadoCivil.ForeColor = 0: LblEstadoCivil.BackStyle = 0
    CboEstadoCivil.Left = 334: CboEstadoCivil.Top = 122: CboEstadoCivil.Width = 118: CboEstadoCivil.Height = 20
    
    ' Linha 4: Profissão | Bairro
    LblProfissao.Left = 16: LblProfissao.Top = 148: LblProfissao.Width = 210: LblProfissao.Height = 12: LblProfissao.Caption = "Profissão:": LblProfissao.ForeColor = 0: LblProfissao.BackStyle = 0
    TxtProfissao.Left = 16: TxtProfissao.Top = 160: TxtProfissao.Width = 210: TxtProfissao.Height = 20
    
    LblBairro.Left = 242: LblBairro.Top = 148: LblBairro.Width = 210: LblBairro.Height = 12: LblBairro.Caption = "Bairro:": LblBairro.ForeColor = 0: LblBairro.BackStyle = 0
    TxtBairro.Left = 242: TxtBairro.Top = 160: TxtBairro.Width = 210: TxtBairro.Height = 20
    
    ' Linha 5: Endereço Completo
    LblEndereco.Left = 16: LblEndereco.Top = 186: LblEndereco.Width = 260: LblEndereco.Height = 12: LblEndereco.Caption = "Endereço Completo (Rua, Nº, Compl.):"
    TxtEndereco.Left = 16: TxtEndereco.Top = 198: TxtEndereco.Width = 436: TxtEndereco.Height = 20
    
    ' Linha 6: Data Nascimento | Idade | Botão Salvar
    LblDataNasc.Left = 16: LblDataNasc.Top = 224: LblDataNasc.Width = 105: LblDataNasc.Height = 12: LblDataNasc.Caption = "Data Nascimento:": LblDataNasc.ForeColor = 0: LblDataNasc.BackStyle = 0
    TxtDataNasc.Left = 16: TxtDataNasc.Top = 236: TxtDataNasc.Width = 105: TxtDataNasc.Height = 20
    
    LblIdade.Left = 132: LblIdade.Top = 224: LblIdade.Width = 80: LblIdade.Height = 12: LblIdade.Caption = "Idade (Auto):": LblIdade.ForeColor = 0: LblIdade.BackStyle = 0
    TxtIdade.Left = 132: TxtIdade.Top = 236: TxtIdade.Width = 85: TxtIdade.Height = 20
    TxtIdade.Locked = True: TxtIdade.BackColor = 15790320: TxtIdade.TabStop = False
    
    BtSalvar.Left = 336: BtSalvar.Top = 232: BtSalvar.Width = 116: BtSalvar.Height = 26
    
    ' Pesquisa & Lista
    TxtPesquisa.Left = 16: TxtPesquisa.Top = 268: TxtPesquisa.Width = 404: TxtPesquisa.Height = 20
    LblPesquisa.Left = 22: LblPesquisa.Top = 271: LblPesquisa.Width = 240: LblPesquisa.Height = 14
    CommandButton2.Left = 424: CommandButton2.Top = 268: CommandButton2.Width = 28: CommandButton2.Height = 20
    
    LblColunas.Left = 18: LblColunas.Top = 294: LblColunas.Width = 434: LblColunas.Height = 12
    LblColunas.Caption = "Cód   Nome do Cliente                            CPF/CNPJ          Telefone         Bairro           Idade"
    
    LstDados.Left = 16: LstDados.Top = 308: LstDados.Width = 436: LstDados.Height = 140
    LstDados.ColumnCount = 7
    LstDados.ColumnWidths = "28 pt;135 pt;72 pt;68 pt;68 pt;45 pt;0 pt"
    
    BtNovo.Left = 16: BtNovo.Top = 456: BtNovo.Width = 80: BtNovo.Height = 26
    BtExcluir.Left = 104: BtExcluir.Top = 456: BtExcluir.Width = 80: BtExcluir.Height = 26
    
    ' Ordem exata do TAB (cima para baixo, esquerda para direita)
    TxtNome.TabIndex = 0
    TxtCPF.TabIndex = 1
    TxtRG.TabIndex = 2
    TxtOrgaoEmissor.TabIndex = 3
    TxtCEP.TabIndex = 4
    TxtTelefone.TabIndex = 5
    TxtEmail.TabIndex = 6
    CboEstadoCivil.TabIndex = 7
    TxtProfissao.TabIndex = 8
    TxtBairro.TabIndex = 9
    TxtEndereco.TabIndex = 10
    TxtDataNasc.TabIndex = 11
    BtSalvar.TabIndex = 12
    TxtPesquisa.TabIndex = 13
    CommandButton2.TabIndex = 14
    LstDados.TabIndex = 15
    BtNovo.TabIndex = 16
    BtExcluir.TabIndex = 17
    On Error GoTo 0
End Sub

Private Sub UserForm_Initialize()
    Call ConfigurarLayoutClientes
    
    CboEstadoCivil.Clear
    CboEstadoCivil.AddItem "Solteiro(a)"
    CboEstadoCivil.AddItem "Casado(a)"
    CboEstadoCivil.AddItem "Divorciado(a)"
    CboEstadoCivil.AddItem "Viúvo(a)"
    CboEstadoCivil.AddItem "União Estável"
    
    Call ModClientes.LimparCampos
    Call ModClientes.BuscarClientes
End Sub

Private Sub BtSalvar_Click()
    Call ModClientes.SalvarClientes
End Sub

Private Sub BtNovo_Click()
    Call ModClientes.LimparCampos
End Sub

Private Sub BtExcluir_Click()
    Call ModClientes.ExcluirCliente
End Sub

Public Sub AtualizarIdadeAutomatica()
    Dim s As String
    s = Trim(TxtDataNasc.Text)
    If s = "" Then
        TxtIdade.Text = ""
        Exit Sub
    End If
    
    If Len(s) >= 8 And InStr(s, "/") > 0 Then
        Dim partes() As String
        partes = Split(s, "/")
        If UBound(partes) = 2 Then
            If Len(partes(2)) = 4 And IsDate(s) Then
                TxtIdade.Text = ModClientes.CalcularIdade(s) & " anos"
                Exit Sub
            End If
        End If
    End If
    
    Dim soNumeros As String, i As Long, ch As String
    soNumeros = ""
    For i = 1 To Len(s)
        ch = mid(s, i, 1)
        If ch >= "0" And ch <= "9" Then soNumeros = soNumeros & ch
    Next i
    
    If Len(soNumeros) = 8 Then
        Dim dtFormatada As String
        dtFormatada = Left(soNumeros, 2) & "/" & mid(soNumeros, 3, 2) & "/" & mid(soNumeros, 5, 4)
        If IsDate(dtFormatada) Then
            TxtIdade.Text = ModClientes.CalcularIdade(dtFormatada) & " anos"
            Exit Sub
        End If
    End If
End Sub

Private Sub TxtDataNasc_Change()
    Static formatando As Boolean
    If formatando Then Exit Sub
    
    Dim s As String, limpo As String, i As Long, ch As String, novo As String
    s = TxtDataNasc.Text
    If s = "" Then
        TxtIdade.Text = ""
        Exit Sub
    End If
    
    ' Extrai até 8 dígitos e aplica máscara progressiva DD/MM/AAAA completa (corrige BUG DD/MMAAAA)
    For i = 1 To Len(s)
        ch = mid(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            If Len(limpo) < 8 Then limpo = limpo & ch
        End If
    Next i
    
    If Len(limpo) <= 2 Then
        novo = limpo
    ElseIf Len(limpo) <= 4 Then
        novo = Left(limpo, 2) & "/" & mid(limpo, 3)
    Else
        novo = Left(limpo, 2) & "/" & mid(limpo, 3, 2) & "/" & mid(limpo, 5)
    End If
    
    If novo <> s Then
        formatando = True
        TxtDataNasc.Text = novo
        TxtDataNasc.SelStart = Len(novo)
        formatando = False
    End If
    
    Call AtualizarIdadeAutomatica
End Sub

Private Sub TxtDataNasc_AfterUpdate()
    Call AtualizarIdadeAutomatica
End Sub

Private Sub LstDados_Click()
    If LstDados.ListIndex = -1 Then Exit Sub
    
    ModClientes.vIDCliente = LstDados.List(LstDados.ListIndex, 0)
    TxtNome.Text = LstDados.List(LstDados.ListIndex, 1)
    TxtCPF.Text = LstDados.List(LstDados.ListIndex, 2)
    TxtTelefone.Text = LstDados.List(LstDados.ListIndex, 3)
    
    On Error Resume Next
    TxtBairro.Text = LstDados.List(LstDados.ListIndex, 4)
    TxtIdade.Text = LstDados.List(LstDados.ListIndex, 5)
    TxtEndereco.Text = LstDados.List(LstDados.ListIndex, 6)
    
    Dim wsC As Worksheet
    Set wsC = ThisWorkbook.Sheets("CLIENTES")
    Dim cel As Range
    Set cel = wsC.Range("A:A").Find(What:=ModClientes.vIDCliente, LookIn:=xlValues, LookAt:=xlWhole)
    If Not cel Is Nothing Then
        TxtEmail.Text = cel.Offset(0, 4).Text
        TxtDataNasc.Text = cel.Offset(0, 7).Text
        TxtRG.Text = cel.Offset(0, 9).Text
        TxtOrgaoEmissor.Text = cel.Offset(0, 10).Text
        TxtCEP.Text = cel.Offset(0, 11).Text
        TxtProfissao.Text = cel.Offset(0, 12).Text
        CboEstadoCivil.Text = cel.Offset(0, 13).Text
        Call AtualizarIdadeAutomatica
    End If
    On Error GoTo 0
    
    BtSalvar.Caption = "ALTERAR"
    On Error Resume Next
    BtExcluir.Enabled = True
    On Error GoTo 0
End Sub

Private Sub TxtPesquisa_Change()
    If TxtPesquisa.Text <> Empty Then
        LblPesquisa.Visible = False
    Else
        LblPesquisa.Visible = True
    End If
    Call ModClientes.BuscarClientes
End Sub

Private Sub LblPesquisa_Click()
    TxtPesquisa.SetFocus
End Sub

Private Sub CommandButton2_Click()
    TxtPesquisa.Text = ""
    LblPesquisa.Visible = True
    TxtPesquisa.SetFocus
    Call ModClientes.BuscarClientes
End Sub

