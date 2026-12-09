VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FormVendas 
   Caption         =   "UserForm1"
   ClientHeight    =   10703
   ClientLeft      =   91
   ClientTop       =   406
   ClientWidth     =   10521
   OleObjectBlob   =   "FormVendas.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "FormVendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public bBloqueiaEventos As Boolean
Private bBloqueiaBuscaCli As Boolean
Private bBloqueiaBuscaProd As Boolean
Private sUltimoFiltroCli As String
Private sUltimoFiltroProd As String

Private Sub ConfigurarLayoutPDV()
    On Error Resume Next
    Me.Width = 560
    Me.Height = 594
    
    ' Topo
    LblTitulo.Left = 18: LblTitulo.Top = 10: LblTitulo.Width = 240: LblTitulo.Height = 22
    LblNV.Left = 288: LblNV.Top = 14: LblNV.Width = 55: LblNV.Height = 16
    TxtIDVenda.Left = 344: TxtIDVenda.Top = 10: TxtIDVenda.Width = 50: TxtIDVenda.Height = 20
    LblDt.Left = 402: LblDt.Top = 14: LblDt.Width = 35: LblDt.Height = 16
    TxtData.Left = 438: TxtData.Top = 10: TxtData.Width = 88: TxtData.Height = 20
    TxtData.Locked = False: TxtData.BackColor = &H80000005
    
    LblOperadorBadge.Left = 18: LblOperadorBadge.Top = 34: LblOperadorBadge.Width = 240: LblOperadorBadge.Height = 18
    BtTrocarOp.Left = 264: BtTrocarOp.Top = 33: BtTrocarOp.Width = 54: BtTrocarOp.Height = 20
    BtRelatorios.Left = 324: BtRelatorios.Top = 33: BtRelatorios.Width = 78: BtRelatorios.Height = 20
    ImgLogo.Left = 410: ImgLogo.Top = 33: ImgLogo.Width = 116: ImgLogo.Height = 20
    
    ' Cliente & Produto
    LblCli.Left = 18: LblCli.Top = 56: LblCli.Width = 140: LblCli.Height = 12
    CboCliente.Left = 18: CboCliente.Top = 70: CboCliente.Width = 508: CboCliente.Height = 22
    CboCliente.MatchEntry = 2: CboCliente.Style = 0
    
    LblProd.Left = 18: LblProd.Top = 96: LblProd.Width = 120: LblProd.Height = 12
    CboProduto.Left = 18: CboProduto.Top = 110: CboProduto.Width = 246: CboProduto.Height = 22
    CboProduto.MatchEntry = 2: CboProduto.Style = 0
    
    LblPr.Left = 270: LblPr.Top = 96: LblPr.Width = 65: LblPr.Height = 12
    TxtPrecoUnit.Left = 270: TxtPrecoUnit.Top = 110: TxtPrecoUnit.Width = 68: TxtPrecoUnit.Height = 22
    
    LblQtd.Left = 344: LblQtd.Top = 96: LblQtd.Width = 38: LblQtd.Height = 12
    TxtQtd.Left = 344: TxtQtd.Top = 110: TxtQtd.Width = 40: TxtQtd.Height = 22
    
    LblSub.Left = 390: LblSub.Top = 96: LblSub.Width = 65: LblSub.Height = 12
    TxtSubtotalItem.Left = 390: TxtSubtotalItem.Top = 110: TxtSubtotalItem.Width = 72: TxtSubtotalItem.Height = 22
    
    BtAdicionarItem.Left = 468: BtAdicionarItem.Top = 109: BtAdicionarItem.Width = 58: BtAdicionarItem.Height = 24
    
    ' Carrinho
    LblCarrinho.Left = 18: LblCarrinho.Top = 138: LblCarrinho.Width = 220: LblCarrinho.Height = 14
    LblColunasCart.Left = 18: LblColunasCart.Top = 152: LblColunasCart.Width = 508: LblColunasCart.Height = 12
    LstItens.Left = 18: LstItens.Top = 165: LstItens.Width = 508: LstItens.Height = 96
    
    BtRemoverItem.Left = 18: BtRemoverItem.Top = 278: BtRemoverItem.Width = 84: BtRemoverItem.Height = 22
    
    ' Barra de Totais Segmentada: Bruto - Desconto (Procedimentos) + Juros/Taxa (Repasse Cartão) = TOTAL FINAL
    LblTB.Left = 108: LblTB.Top = 266: LblTB.Width = 84: LblTB.Height = 12: LblTB.Caption = "Total Bruto:": LblTB.Font.Size = 8.5
    TxtTotalBruto.Left = 108: TxtTotalBruto.Top = 279: TxtTotalBruto.Width = 84: TxtTotalBruto.Height = 21: TxtTotalBruto.Font.Size = 9
    
    LblDC.Left = 198: LblDC.Top = 266: LblDC.Width = 86: LblDC.Height = 12: LblDC.Caption = "Desconto (R$):": LblDC.Font.Size = 8.5
    TxtDesconto.Left = 198: TxtDesconto.Top = 279: TxtDesconto.Width = 86: TxtDesconto.Height = 21: TxtDesconto.Font.Size = 9.5
    
    LblAcresc.Left = 290: LblAcresc.Top = 266: LblAcresc.Width = 96: LblAcresc.Height = 12: LblAcresc.Caption = "Juros / Taxa (+):": LblAcresc.Font.Size = 8.5
    TxtAcrescimo.Left = 290: TxtAcrescimo.Top = 279: TxtAcrescimo.Width = 96: TxtAcrescimo.Height = 21: TxtAcrescimo.Font.Size = 9.5
    TxtAcrescimo.Locked = True: TxtAcrescimo.BackColor = &H8000000F
    
    LblTL.Left = 392: LblTL.Top = 266: LblTL.Width = 134: LblTL.Height = 12: LblTL.Caption = "TOTAL FINAL:": LblTL.Font.Size = 8.5
    TxtTotalLiquido.Left = 392: TxtTotalLiquido.Top = 278: TxtTotalLiquido.Width = 134: TxtTotalLiquido.Height = 22: TxtTotalLiquido.Font.Size = 11
    
    ' Seção Multi-Pagamento (Segmentação PIX / Cartão / NF-e / Taxas Ton)
    LblFp.Left = 18: LblFp.Top = 307: LblFp.Width = 118: LblFp.Height = 12: LblFp.Caption = "Forma de Pagamento:"
    CboFormaPagto.Left = 18: CboFormaPagto.Top = 321: CboFormaPagto.Width = 118: CboFormaPagto.Height = 22
    
    LblValorPagto.Left = 140: LblValorPagto.Top = 307: LblValorPagto.Width = 66: LblValorPagto.Height = 12
    TxtValorPagto.Left = 140: TxtValorPagto.Top = 321: TxtValorPagto.Width = 66: TxtValorPagto.Height = 22
    
    LblParcelas.Left = 210: LblParcelas.Top = 307: LblParcelas.Width = 64: LblParcelas.Height = 12
    CboParcelas.Left = 210: CboParcelas.Top = 321: CboParcelas.Width = 64: CboParcelas.Height = 22
    
    LblTaxa.Left = 278: LblTaxa.Top = 307: LblTaxa.Width = 50: LblTaxa.Height = 12: LblTaxa.Caption = "Taxa (%):"
    TxtTaxaCartao.Left = 278: TxtTaxaCartao.Top = 321: TxtTaxaCartao.Width = 50: TxtTaxaCartao.Height = 22
    TxtTaxaCartao.BackColor = &H80000005: TxtTaxaCartao.Locked = False
    
    ChkRepassarTaxa.Left = 334: ChkRepassarTaxa.Top = 306: ChkRepassarTaxa.Width = 96: ChkRepassarTaxa.Height = 16: ChkRepassarTaxa.Caption = "Repassar taxa"
    ChkComNFe.Left = 334: ChkComNFe.Top = 324: ChkComNFe.Width = 96: ChkComNFe.Height = 16
    BtAddPagto.Left = 434: BtAddPagto.Top = 318: BtAddPagto.Width = 92: BtAddPagto.Height = 25
    
    LblColsPagtos.Left = 18: LblColsPagtos.Top = 348: LblColsPagtos.Width = 508: LblColsPagtos.Height = 12
    LstPagamentos.Left = 18: LstPagamentos.Top = 362: LstPagamentos.Width = 508: LstPagamentos.Height = 60
    
    BtRemoverPagto.Left = 18: BtRemoverPagto.Top = 426: BtRemoverPagto.Width = 92: BtRemoverPagto.Height = 20
    TxtRestante.Left = 116: TxtRestante.Top = 426: TxtRestante.Width = 152: TxtRestante.Height = 20
    
    LblTaxaRS.Left = 274: LblTaxaRS.Top = 429: LblTaxaRS.Width = 76: LblTaxaRS.Height = 14: LblTaxaRS.Caption = "Total Taxas:"
    TxtTaxaRS.Left = 352: TxtTaxaRS.Top = 426: TxtTaxaRS.Width = 174: TxtTaxaRS.Height = 20
    
    ' Resumo Executivo Financeiro / Fiscal no rodapé
    LblPrevisaoRec.Left = 18: LblPrevisaoRec.Top = 452: LblPrevisaoRec.Width = 155: LblPrevisaoRec.Height = 12
    TxtValorReceber.Left = 18: TxtValorReceber.Top = 466: TxtValorReceber.Width = 140: TxtValorReceber.Height = 22
    
    LblSegResumo.Left = 166: LblSegResumo.Top = 452: LblSegResumo.Width = 220: LblSegResumo.Height = 12
    TxtSegResumo.Left = 166: TxtSegResumo.Top = 466: TxtSegResumo.Width = 360: TxtSegResumo.Height = 22
    
    LblValorParcela.Left = 18: LblValorParcela.Top = 494: LblValorParcela.Width = 95: LblValorParcela.Height = 14
    TxtValorParcela.Left = 116: TxtValorParcela.Top = 492: TxtValorParcela.Width = 410: TxtValorParcela.Height = 20
    
    ' Botões principais
    BtNovaVenda.Left = 18: BtNovaVenda.Top = 520: BtNovaVenda.Width = 145: BtNovaVenda.Height = 32
    BtFinalizarVenda.Left = 336: BtFinalizarVenda.Top = 520: BtFinalizarVenda.Width = 190: BtFinalizarVenda.Height = 32
    
    TxtDesconto.ControlTipText = "Desconto comercial dos procedimentos/pacote em R$ (ex: 300). Não é alterado pelo repasse da maquininha."
    TxtAcrescimo.ControlTipText = "Acréscimo / juros de parcelamento repassados ao cliente pelo cartão (calculado pelo botão Repassar taxa)."
    TxtTaxaCartao.ControlTipText = "Taxa (%) base Ton 30k+ (caixa branca editável — altere livremente se necessário)"
    ChkRepassarTaxa.ControlTipText = "Marque para repassar a taxa (%) ao cliente e manter o valor cheio líquido (Base / (1 - Taxa%))"
    ChkComNFe.ControlTipText = "Marcar para valores que emitem NF-e (Cartão/Boleto já marcam sozinhos; PIX/Dinheiro só se o cliente pedir nota)"
    
    TxtData.TabIndex = 0
    CboCliente.TabIndex = 1
    CboProduto.TabIndex = 2
    TxtPrecoUnit.TabIndex = 3
    TxtQtd.TabIndex = 4
    BtAdicionarItem.TabIndex = 5
    LstItens.TabIndex = 6
    BtRemoverItem.TabIndex = 7
    TxtDesconto.TabIndex = 8
    CboFormaPagto.TabIndex = 9
    TxtValorPagto.TabIndex = 10
    CboParcelas.TabIndex = 11
    TxtTaxaCartao.TabIndex = 12
    ChkRepassarTaxa.TabIndex = 13
    ChkComNFe.TabIndex = 14
    BtAddPagto.TabIndex = 15
    LstPagamentos.TabIndex = 16
    BtRemoverPagto.TabIndex = 17
    BtFinalizarVenda.TabIndex = 18
    BtNovaVenda.TabIndex = 19
    On Error GoTo 0
End Sub

Private Sub UserForm_Initialize()
    Me.Caption = "Emissão de Vendas (PDV) — Multi-Pagamento"
    Call ConfigurarLayoutPDV
    sUltimoFiltroCli = ""
    sUltimoFiltroProd = ""
    Call ModVendas.IniciarNovaVenda
End Sub

Private Function EhTeclaNavegacao(ByVal KeyCode As Integer) As Boolean
    Select Case KeyCode
        Case vbKeyUp, vbKeyDown, vbKeyLeft, vbKeyRight, _
             vbKeyReturn, vbKeyTab, vbKeyEscape, _
             vbKeyShift, vbKeyControl, vbKeyMenu, _
             vbKeyHome, vbKeyEnd, vbKeyCapital
            EhTeclaNavegacao = True
        Case Else
            EhTeclaNavegacao = False
    End Select
End Function

Private Sub TxtData_Change()
    Static formatandoDt As Boolean
    If formatandoDt Or bBloqueiaEventos Then Exit Sub
    
    Dim s As String, limpo As String, i As Long, ch As String
    s = TxtData.Text
    If s = "" Then Exit Sub
    
    Dim novoDt As String
    For i = 1 To Len(s)
        ch = mid(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            If Len(limpo) < 8 Then limpo = limpo & ch
        End If
    Next i
    If Len(limpo) <= 2 Then
        novoDt = limpo
    ElseIf Len(limpo) <= 4 Then
        novoDt = Left(limpo, 2) & "/" & mid(limpo, 3)
    Else
        novoDt = Left(limpo, 2) & "/" & mid(limpo, 3, 2) & "/" & mid(limpo, 5)
    End If
    If novoDt <> s Then
        formatandoDt = True
        TxtData.Text = novoDt
        TxtData.SelStart = Len(novoDt)
        formatandoDt = False
    End If
End Sub

Private Sub TxtData_AfterUpdate()
    If bBloqueiaEventos Then Exit Sub
    Dim s As String
    s = Trim(TxtData.Text)
    If s = "" Then
        TxtData.Text = Format(Date, "dd/mm/yyyy")
        Exit Sub
    End If
    If IsDate(s) And Len(s) >= 8 Then
        TxtData.Text = Format(CDate(s), "dd/mm/yyyy")
    Else
        MsgBox "Data inválida! Informe no formato dd/mm/aaaa (ex: " & Format(Date, "dd/mm/yyyy") & ").", vbExclamation, "Data da Venda"
        TxtData.Text = Format(Date, "dd/mm/yyyy")
    End If
End Sub

Private Sub BtTrocarOp_Click()
    Call ModSeguranca.TrocarOperador
End Sub

Private Sub BtRelatorios_Click()
    Call ModRelatorios.AbrirRelatorios
End Sub

' === BUSCA INTELIGENTE DE CLIENTES AO DIGITAR ===
Private Sub CboCliente_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If EhTeclaNavegacao(CInt(KeyCode)) Then Exit Sub
    If bBloqueiaBuscaCli Or bBloqueiaEventos Then Exit Sub
    
    Dim textoDigitado As String
    textoDigitado = CboCliente.Text
    If textoDigitado = sUltimoFiltroCli Then Exit Sub
    
    bBloqueiaBuscaCli = True
    sUltimoFiltroCli = textoDigitado
    Call ModVendas.FiltrarClientes(textoDigitado)
    CboCliente.ListIndex = -1
    CboCliente.Text = textoDigitado
    
    On Error Resume Next
    If CboCliente.ListCount > 0 And Len(Trim(textoDigitado)) > 0 Then
        CboCliente.DropDown
    End If
    CboCliente.SelStart = Len(textoDigitado)
    CboCliente.SelLength = 0
    On Error GoTo 0
    bBloqueiaBuscaCli = False
End Sub

Private Sub CboCliente_Click()
    If bBloqueiaBuscaCli Or bBloqueiaEventos Then Exit Sub
    sUltimoFiltroCli = CboCliente.Text
End Sub

' === BUSCA INTELIGENTE DE PRODUTOS AO DIGITAR ===
Private Sub CboProduto_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If EhTeclaNavegacao(CInt(KeyCode)) Then Exit Sub
    If bBloqueiaBuscaProd Or bBloqueiaEventos Then Exit Sub
    
    Dim textoDigitado As String
    textoDigitado = CboProduto.Text
    If textoDigitado = sUltimoFiltroProd Then Exit Sub
    
    bBloqueiaBuscaProd = True
    sUltimoFiltroProd = textoDigitado
    Call ModVendas.FiltrarProdutos(textoDigitado)
    CboProduto.ListIndex = -1
    CboProduto.Text = textoDigitado
    
    On Error Resume Next
    If CboProduto.ListCount > 0 And Len(Trim(textoDigitado)) > 0 Then
        CboProduto.DropDown
    End If
    CboProduto.SelStart = Len(textoDigitado)
    CboProduto.SelLength = 0
    On Error GoTo 0
    bBloqueiaBuscaProd = False
End Sub

Private Sub CboProduto_Change()
    If bBloqueiaEventos Or bBloqueiaBuscaProd Then Exit Sub
    If CboProduto.ListIndex >= 0 Then
        sUltimoFiltroProd = CboProduto.Text
        Call ModVendas.ProdutoSelecionado
    End If
End Sub

Private Sub CboProduto_Click()
    If bBloqueiaEventos Or bBloqueiaBuscaProd Then Exit Sub
    sUltimoFiltroProd = CboProduto.Text
    Call ModVendas.ProdutoSelecionado
End Sub

Private Sub TxtQtd_Change()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.AtualizarSubtotalItem
End Sub

Private Sub TxtPrecoUnit_Change()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.AtualizarSubtotalItem
End Sub

Private Sub BtAdicionarItem_Click()
    Call ModVendas.AdicionarItem
End Sub

Private Sub LstItens_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Call ModVendas.CarregarItemParaEdicao
End Sub

Private Sub LstItens_Click()
    On Error Resume Next
    BtRemoverItem.Enabled = (LstItens.ListIndex >= 0)
    On Error GoTo 0
End Sub

Private Sub BtRemoverItem_Click()
    Call ModVendas.RemoverItem
End Sub

' === CONTROLE DE MULTI-PAGAMENTO E TAXAS / NF-e ===
Private Sub CboFormaPagto_Change()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.FormaPagtoAlterada
End Sub

Private Sub CboParcelas_Change()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.ParcelaAlterada
End Sub

Private Sub TxtTaxaCartao_Change()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.TaxaCartaoAlterada
End Sub

Private Sub TxtTaxaCartao_AfterUpdate()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.FormatarTaxaCartaoSair
End Sub

Private Sub ChkRepassarTaxa_Click()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.AlternarRepasseTaxa
End Sub

Private Sub TxtValorPagto_Change()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.ValorPagtoAlteradoManualmente
End Sub

Private Sub ChkComNFe_Click()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.AtualizarPrevisaoPagamentos
End Sub

Private Sub BtAddPagto_Click()
    Call ModVendas.AdicionarPagamentoLista
End Sub

Private Sub LstPagamentos_Click()
    On Error Resume Next
    BtRemoverPagto.Enabled = (LstPagamentos.ListIndex >= 0)
    On Error GoTo 0
End Sub

Private Sub BtRemoverPagto_Click()
    Call ModVendas.RemoverPagamentoLista
End Sub

Private Sub TxtDesconto_Change()
    If bBloqueiaEventos Then Exit Sub
    Call ModVendas.DescontoAlteradoManualmente
End Sub

Private Sub BtFinalizarVenda_Click()
    Call ModVendas.FinalizarVenda
End Sub

Private Sub BtNovaVenda_Click()
    If MsgBox("Deseja cancelar esta venda e iniciar uma nova?", vbQuestion + vbYesNo, "Nova Venda") = vbYes Then
        Call ModVendas.IniciarNovaVenda
    End If
End Sub





