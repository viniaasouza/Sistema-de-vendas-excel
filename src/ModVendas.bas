Attribute VB_Name = "ModVendas"
Option Explicit
Option Compare Text

Public vItemIndexEmEdicao As Long
Public gDescManual As Double
Public gRepasseAtivo As Double
Public gBasePagtoSemRepasse As Double
Public gRepassesPagto(1 To 50) As Double
Public gQtdRepassesPagto As Long
Private bEmRecalculoRepasse As Boolean

Public Sub BaixarEstoqueItemVenda(ByVal descProduto As String, ByVal qtdVendida As Long)
    On Error Resume Next
    Dim wsP As Worksheet
    Set wsP = ModProdutosServicos.PlanProdutosServicos()
    If wsP Is Nothing Then Exit Sub
    
    Dim cel As Range
    Set cel = wsP.Range("C:C").Find(What:=Trim(descProduto), LookIn:=xlValues, LookAt:=xlWhole)
    If Not cel Is Nothing Then
        Dim tipoP As String
        tipoP = UCase(Trim(cel.Offset(0, -1).Text))
        If tipoP <> "SERVIÇO" And tipoP <> "SERVICO" Then
            Dim estAtual As Long
            estAtual = val(cel.Offset(0, 4).Value)
            estAtual = estAtual - qtdVendida
            If estAtual < 0 Then estAtual = 0
            wsP.Unprotect "VendasSeguras2026"
            cel.Offset(0, 4).Value = estAtual
            Call ModProdutosServicos.AplicarProtecaoInventario
        End If
    End If
    On Error GoTo 0
End Sub

Private Function PlanVendas() As Worksheet
    Set PlanVendas = ThisWorkbook.Sheets("VENDAS")
End Function

Private Function PlanItensVenda() As Worksheet
    Set PlanItensVenda = ThisWorkbook.Sheets("ITENS_VENDA")
End Function

Private Function PlanPagamentosVenda() As Worksheet
    Set PlanPagamentosVenda = ThisWorkbook.Sheets("PAGAMENTOS_VENDA")
End Function

Private Function PlanProdutos() As Worksheet
    Set PlanProdutos = ModProdutosServicos.PlanProdutosServicos()
End Function

Private Function PlanClientes() As Worksheet
    Set PlanClientes = ThisWorkbook.Sheets("CLIENTES")
End Function

Private Function EhFormaComTaxaPadrao(ByVal fp As String) As Boolean
    Dim u As String
    u = UCase(ModDashboard.RemoverAcentos(Trim(fp)))
    EhFormaComTaxaPadrao = (InStr(1, u, "CARTAO") > 0)
End Function

Private Function EhFormaComNFePadrao(ByVal fp As String) As Boolean
    Dim u As String
    u = UCase(ModDashboard.RemoverAcentos(Trim(fp)))
    ' PIX e Dinheiro por padrão não emitem NF-e nem têm taxa; Cartão e Boleto emitem NF-e por padrão
    EhFormaComNFePadrao = (InStr(1, u, "CARTAO") > 0 Or InStr(1, u, "BOLETO") > 0)
End Function

Private Function LimparParcelasTexto(ByVal rawParc As String) As String
    Dim s As String
    s = Trim(rawParc)
    If InStr(s, "(") > 0 Then
        s = Trim(Left(s, InStr(s, "(") - 1))
    End If
    If s = "" Then s = "1x"
    LimparParcelasTexto = s
End Function

Private Function SomarPagamentosLancados() As Double
    Dim soma As Double, i As Long
    soma = 0#
    With FormVendas.LstPagamentos
        For i = 0 To .ListCount - 1
            soma = soma + ConverterParaDouble(.List(i, 2))
        Next i
    End With
    SomarPagamentosLancados = Round(soma, 2)
End Function

Private Function SomarRepassesLancados() As Double
    Dim s As Double, i As Long
    s = 0#
    For i = 1 To gQtdRepassesPagto
        If i <= 50 Then s = s + gRepassesPagto(i)
    Next i
    SomarRepassesLancados = Round(s, 2)
End Function

Public Function ObterTaxaTonBase(ByVal fp As String, ByVal numParc As Long) As Double
    Dim u As String, chave As String
    u = UCase(ModDashboard.RemoverAcentos(Trim(fp)))
    If InStr(1, u, "DEBITO") > 0 Then
        chave = "TAXA_TON_DEBITO"
    ElseIf InStr(1, u, "CREDITO") > 0 Then
        If numParc < 1 Then numParc = 1
        If numParc > 12 Then numParc = 12
        chave = "TAXA_TON_CREDITO_" & CStr(numParc) & "X"
    Else
        ObterTaxaTonBase = 0#
        Exit Function
    End If

    ' Tenta ler da aba CONFIG (editável pelo usuário), com fallback Ton 30k+/mês
    On Error Resume Next
    Dim wsCfg As Worksheet, cel As Range
    Set wsCfg = ThisWorkbook.Sheets("CONFIG")
    If Not wsCfg Is Nothing Then
        Set cel = wsCfg.Range("A:A").Find(What:=chave, LookIn:=xlValues, LookAt:=xlWhole)
        If Not cel Is Nothing Then
            Dim vRaw As Variant, dPct As Double
            vRaw = cel.Offset(0, 1).Value
            If IsNumeric(vRaw) And Not IsEmpty(vRaw) Then
                dPct = CDbl(vRaw)
                If dPct > 0# And dPct < 1# Then
                    ObterTaxaTonBase = Round(dPct * 100#, 2)
                    Exit Function
                ElseIf dPct >= 1# Then
                    ObterTaxaTonBase = Round(dPct, 2)
                    Exit Function
                End If
            Else
                dPct = ConverterParaDouble(cel.Offset(0, 1).Text)
                If dPct > 0# Then
                    ObterTaxaTonBase = Round(dPct, 2)
                    Exit Function
                End If
            End If
        End If
    End If
    On Error GoTo 0

    ' Fallback Ton Mega+ 30k+/mês (Visa/Master, 1 dia útil)
    If chave = "TAXA_TON_DEBITO" Then
        ObterTaxaTonBase = 1.19
    Else
        Dim tabCred As Variant
        tabCred = Array(2.85, 4.99, 6.06, 7.11, 8.17, 9.22, 9.93, 10.63, 10.91, 10.96, 11.46, 11.51)
        ObterTaxaTonBase = CDbl(tabCred(numParc - 1))
    End If
End Function

Sub IniciarNovaVenda()
    vItemIndexEmEdicao = -1
    
    If Trim(ModSeguranca.vUsuarioAtivo) = "" Then
        Call ModSeguranca.InicializarSessaoPadrao
    End If
    Call ModSeguranca.AtualizarBadgesFormsAbertos
    Call ModRelatorios.CarregarLogoEmImage(FormVendas.ImgLogo)
    
    With FormVendas
        .bBloqueiaEventos = True
        
        Dim linV As Long, novoID As Long
        linV = PlanVendas.Cells(PlanVendas.Rows.Count, "A").End(xlUp).Row
        If linV < 2 Then
            novoID = 1
        Else
            novoID = val(PlanVendas.Cells(linV, "A").Value) + 1
        End If
        .TxtIDVenda.Text = Format(novoID, "0000")
        
        .TxtData.Locked = False
        .TxtData.BackColor = &H80000005
        .TxtData.Text = Format(Date, "dd/mm/yyyy")
        
        Call FiltrarClientes("")
        .CboCliente.Text = ""
        
        Call FiltrarProdutos("")
        .CboProduto.Text = ""
        .TxtPrecoUnit.Text = ""
        .TxtQtd.Text = "1"
        .TxtSubtotalItem.Text = ""
        
        .LstItens.Clear
        .LstItens.ColumnCount = 6
        .LstItens.ColumnWidths = "28 pt;32 pt;190 pt;66 pt;42 pt;70 pt"
        .BtRemoverItem.Enabled = False
        
        .CboFormaPagto.Clear
        .CboFormaPagto.AddItem "Dinheiro"
        .CboFormaPagto.AddItem "PIX"
        .CboFormaPagto.AddItem "Cartão de Crédito"
        .CboFormaPagto.AddItem "Cartão de Débito"
        .CboFormaPagto.AddItem "Boleto Bancário"
        .CboFormaPagto.ListIndex = 1 ' PIX padrão prático
        
        .LstPagamentos.Clear
        .LstPagamentos.ColumnCount = 8
        .LstPagamentos.ColumnWidths = "22 pt;105 pt;64 pt;36 pt;48 pt;58 pt;68 pt;52 pt"
        .BtRemoverPagto.Enabled = False
        
        .TxtTotalBruto.Text = "R$ 0,00"
        .TxtDesconto.Text = ""
        .TxtAcrescimo.Text = "R$ 0,00"
        .TxtTotalLiquido.Text = "R$ 0,00"
        .TxtValorPagto.Text = "0,00"
        
        .CboParcelas.Clear
        .CboParcelas.AddItem "1x (à vista)"
        .CboParcelas.ListIndex = 0
        .CboParcelas.Enabled = False
        
        .TxtTaxaCartao.Text = "0,00%"
        .TxtTaxaCartao.Enabled = False
        .TxtTaxaCartao.Locked = False
        .TxtTaxaCartao.BackColor = &H8000000F
        .ChkRepassarTaxa.Value = False
        .ChkRepassarTaxa.Enabled = False
        .ChkComNFe.Value = False
        gDescManual = 0#
        gRepasseAtivo = 0#
        gBasePagtoSemRepasse = 0#
        gQtdRepassesPagto = 0
        Erase gRepassesPagto
        
        .TxtRestante.Text = "Restante: R$ 0,00"
        .TxtValorReceber.Text = "R$ 0,00"
        .TxtValorParcela.Text = "Aguardando itens..."
        .TxtTaxaRS.Text = "R$ 0,00 (0,00%)"
        .TxtSegResumo.Text = "Sem NF-e (PIX/Din): R$ 0,00 | Base NF-e: R$ 0,00"
        
        .bBloqueiaEventos = False
        On Error Resume Next
        .CboCliente.SetFocus
        On Error GoTo 0
    End With
End Sub

Sub FormaPagtoAlterada()
    With FormVendas
        .bBloqueiaEventos = True

        Dim fp As String, taxaBase As Double
        fp = .CboFormaPagto.Text

        If InStr(1, ModDashboard.RemoverAcentos(fp), "Credito", vbTextCompare) > 0 Then
            .CboParcelas.Enabled = True
            .TxtTaxaCartao.Enabled = True
            .TxtTaxaCartao.Locked = False
            .TxtTaxaCartao.BackColor = &H80000005
            .ChkRepassarTaxa.Enabled = True
            .ChkComNFe.Value = True

            .CboParcelas.Clear
            Dim i As Long
            For i = 1 To 12
                If i = 1 Then
                    .CboParcelas.AddItem "1x (à vista)"
                Else
                    .CboParcelas.AddItem i & "x"
                End If
            Next i
            .CboParcelas.ListIndex = 0
            taxaBase = ObterTaxaTonBase(fp, 1)
            .TxtTaxaCartao.Text = Format(taxaBase / 100#, "0.00%")

        ElseIf InStr(1, ModDashboard.RemoverAcentos(fp), "Debito", vbTextCompare) > 0 Then
            .CboParcelas.Clear
            .CboParcelas.AddItem "1x (à vista)"
            .CboParcelas.ListIndex = 0
            .CboParcelas.Enabled = False

            .TxtTaxaCartao.Enabled = True
            .TxtTaxaCartao.Locked = False
            .TxtTaxaCartao.BackColor = &H80000005
            .ChkRepassarTaxa.Enabled = True
            taxaBase = ObterTaxaTonBase(fp, 1)
            .TxtTaxaCartao.Text = Format(taxaBase / 100#, "0.00%")
            .ChkComNFe.Value = True

        ElseIf InStr(1, ModDashboard.RemoverAcentos(fp), "Boleto", vbTextCompare) > 0 Then
            .CboParcelas.Clear
            .CboParcelas.AddItem "1x (à vista)"
            .CboParcelas.ListIndex = 0
            .CboParcelas.Enabled = False

            .TxtTaxaCartao.Enabled = True
            .TxtTaxaCartao.Locked = False
            .TxtTaxaCartao.BackColor = &H80000005
            .ChkRepassarTaxa.Enabled = True
            .TxtTaxaCartao.Text = "0,00%"
            .ChkComNFe.Value = True

        Else
            ' PIX ou Dinheiro -> Sem Taxa e Sem NF-e por padrão (com NF-e opcional via checkbox)
            .CboParcelas.Clear
            .CboParcelas.AddItem "1x (à vista)"
            .CboParcelas.ListIndex = 0
            .CboParcelas.Enabled = False

            .TxtTaxaCartao.Enabled = False
            .TxtTaxaCartao.BackColor = &H8000000F
            .TxtTaxaCartao.Text = "0,00%"
            .ChkRepassarTaxa.Value = False
            .ChkRepassarTaxa.Enabled = False
            .ChkComNFe.Value = False
        End If

        .bBloqueiaEventos = False
        If .ChkRepassarTaxa.Value = True Then
            Call AplicarRepasseTaxaCliente
        ElseIf gRepasseAtivo <> 0# Then
            gRepasseAtivo = 0#
            Call AtualizarCampoAcrescimo
            Call RecalcularTotaisVenda
        Else
            Call AtualizarPrevisaoPagamentos
        End If
    End With
End Sub

Private Sub AtualizarCampoAcrescimo()
    Dim totAcresc As Double
    totAcresc = Round(SomarRepassesLancados() + gRepasseAtivo, 2)
    With FormVendas
        .bBloqueiaEventos = True
        .TxtAcrescimo.Text = Format(totAcresc, "R$ #,##0.00")
        .bBloqueiaEventos = False
    End With
End Sub

Private Function CalcularBasePosDescontoRestante() As Double
    Dim tb As Double, descCom As Double, i As Long
    With FormVendas
        tb = 0#
        For i = 0 To .LstItens.ListCount - 1
            tb = tb + ConverterParaDouble(.LstItens.List(i, 5))
        Next i
        descCom = ConverterParaDouble(.TxtDesconto.Text)
        If descCom > tb Then descCom = tb
        Dim jaPagoSemRepasse As Double
        jaPagoSemRepasse = SomarPagamentosLancados() - SomarRepassesLancados()
        Dim res As Double
        res = Round(tb - descCom - jaPagoSemRepasse, 2)
        If res < 0# Then res = 0#
        CalcularBasePosDescontoRestante = res
    End With
End Function

Sub ParcelaAlterada()
    With FormVendas
        Dim numP As Long, taxaBase As Double
        numP = CLng(val(LimparParcelasTexto(.CboParcelas.Text)))
        If numP < 1 Then numP = 1
        taxaBase = ObterTaxaTonBase(.CboFormaPagto.Text, numP)
        .bBloqueiaEventos = True
        .TxtTaxaCartao.Text = Format(taxaBase / 100#, "0.00%")
        .bBloqueiaEventos = False

        If .ChkRepassarTaxa.Value = True Then
            Call AplicarRepasseTaxaCliente
        Else
            Call AtualizarPrevisaoPagamentos
        End If
    End With
End Sub

Sub TaxaCartaoAlterada()
    If FormVendas.ChkRepassarTaxa.Value = True Then
        Call AplicarRepasseTaxaCliente
    Else
        Call AtualizarPrevisaoPagamentos
    End If
End Sub

Sub FormatarTaxaCartaoSair()
    Dim p As Double
    p = ConverterParaDouble(FormVendas.TxtTaxaCartao.Text)
    If p < 0# Then p = 0#
    If p > 95# Then p = 95#
    FormVendas.bBloqueiaEventos = True
    FormVendas.TxtTaxaCartao.Text = Format(p / 100#, "0.00%")
    FormVendas.bBloqueiaEventos = False
End Sub

Sub ValorPagtoAlteradoManualmente()
    If Not FormVendas.ChkRepassarTaxa.Value Then
        gBasePagtoSemRepasse = Round(ConverterParaDouble(FormVendas.TxtValorPagto.Text), 2)
    End If
    Call AtualizarPrevisaoPagamentos
End Sub

Sub DescontoAlteradoManualmente()
    ' Desconto comercial é 100% independente do repasse da maquininha!
    gDescManual = Round(ConverterParaDouble(FormVendas.TxtDesconto.Text), 2)
    If FormVendas.ChkRepassarTaxa.Value = True Then
        gBasePagtoSemRepasse = CalcularBasePosDescontoRestante()
        Call AplicarRepasseTaxaCliente
    Else
        Call RecalcularTotaisVenda
    End If
End Sub

Sub AlternarRepasseTaxa()
    With FormVendas
        If .ChkRepassarTaxa.Value = True Then
            If gRepasseAtivo = 0# Then
                Dim curVal As Double
                curVal = Round(ConverterParaDouble(.TxtValorPagto.Text), 2)
                If curVal > 0# Then
                    gBasePagtoSemRepasse = curVal
                Else
                    gBasePagtoSemRepasse = CalcularBasePosDescontoRestante()
                End If
            End If
            Call AplicarRepasseTaxaCliente
        Else
            gRepasseAtivo = 0#
            Call AtualizarCampoAcrescimo
            Call RecalcularTotaisVenda
        End If
    End With
End Sub

Sub AplicarRepasseTaxaCliente()
    With FormVendas
        If .ChkRepassarTaxa.Value = False Then Exit Sub

        Dim baseValor As Double
        baseValor = gBasePagtoSemRepasse
        If baseValor <= 0# Then
            baseValor = CalcularBasePosDescontoRestante()
            gBasePagtoSemRepasse = baseValor
        End If

        Dim taxaPct As Double, valorComRepasse As Double
        taxaPct = ConverterParaDouble(.TxtTaxaCartao.Text) / 100#
        If taxaPct < 0# Then taxaPct = 0#
        If taxaPct >= 0.95 Then taxaPct = 0.95

        If baseValor > 0# And taxaPct > 0# Then
            valorComRepasse = Round(baseValor / (1# - taxaPct), 2)
            gRepasseAtivo = Round(valorComRepasse - baseValor, 2)
        Else
            valorComRepasse = baseValor
            gRepasseAtivo = 0#
        End If

        Call AtualizarCampoAcrescimo

        .bBloqueiaEventos = True
        .TxtValorPagto.Text = Format(valorComRepasse, "#,##0.00")
        .bBloqueiaEventos = False

        bEmRecalculoRepasse = True
        Call RecalcularTotaisVenda
        bEmRecalculoRepasse = False
    End With
End Sub

Sub FiltrarClientes(ByVal textoBusca As String)
    Dim ultLin As Long, r As Long
    ultLin = PlanClientes.Cells(PlanClientes.Rows.Count, "A").End(xlUp).Row
    
    With FormVendas.CboCliente
        .Clear
        If ultLin < 2 Then Exit Sub
        
        Dim busca As String
        busca = UCase(ModDashboard.RemoverAcentos(Trim(textoBusca)))
        
        For r = 2 To ultLin
            Dim idCli As String, nomeCli As String, docCli As String, nomeLimpo As String
            idCli = PlanClientes.Cells(r, "A").Text
            nomeCli = PlanClientes.Cells(r, "B").Text
            docCli = PlanClientes.Cells(r, "C").Text
            nomeLimpo = UCase(ModDashboard.RemoverAcentos(nomeCli))
            
            If busca = "" Or InStr(1, nomeLimpo, busca) > 0 Or InStr(1, docCli, busca) > 0 Then
                .AddItem nomeCli & " (" & idCli & ")"
            End If
        Next r
    End With
End Sub

Sub FiltrarProdutos(ByVal textoBusca As String)
    Dim ultLin As Long, r As Long
    ultLin = PlanProdutos.Cells(PlanProdutos.Rows.Count, "A").End(xlUp).Row
    
    With FormVendas.CboProduto
        .Clear
        If ultLin < 2 Then Exit Sub
        
        Dim busca As String
        busca = UCase(ModDashboard.RemoverAcentos(Trim(textoBusca)))
        
        For r = 2 To ultLin
            Dim idProd As String, descProd As String, descLimpa As String
            idProd = Trim(PlanProdutos.Cells(r, "A").Text)
            descProd = Trim(PlanProdutos.Cells(r, "C").Text)
            descLimpa = UCase(ModDashboard.RemoverAcentos(descProd))
            
            If idProd <> "" And descProd <> "" Then
                If busca = "" Or InStr(1, descLimpa, busca) > 0 Then
                    .AddItem descProd & " (" & idProd & ")"
                End If
            End If
        Next r
    End With
End Sub

Sub LimparCamposItem()
    With FormVendas
        .bBloqueiaEventos = True
        .CboProduto.Text = ""
        .TxtPrecoUnit.Text = ""
        .TxtQtd.Text = "1"
        .TxtSubtotalItem.Text = ""
        .bBloqueiaEventos = False
        vItemIndexEmEdicao = -1
        .BtAdicionarItem.Caption = "ADICIONAR"
        .BtAdicionarItem.BackColor = 16744576
    End With
End Sub

Sub ProdutoSelecionado()
    With FormVendas
        If .CboProduto.ListIndex = -1 And Trim(.CboProduto.Text) = "" Then
            .TxtPrecoUnit.Text = ""
            .TxtSubtotalItem.Text = ""
            Exit Sub
        End If
        
        Dim strProd As String, idProd As String
        strProd = .CboProduto.Text
        
        Dim p1 As Long, p2 As Long
        p1 = InStrRev(strProd, "(")
        p2 = InStrRev(strProd, ")")
        
        Dim linProd As Range
        If p1 > 0 And p2 > p1 Then
            idProd = mid(strProd, p1 + 1, p2 - p1 - 1)
            Set linProd = PlanProdutos.Range("A:A").Find(What:=idProd, LookIn:=xlValues, LookAt:=xlWhole)
        Else
            Set linProd = PlanProdutos.Range("C:C").Find(What:=Trim(strProd), LookIn:=xlValues, LookAt:=xlWhole)
        End If
        
        If Not linProd Is Nothing Then
            Dim vPrecoVenda As Double
            vPrecoVenda = ConverterParaDouble(PlanProdutos.Cells(linProd.Row, "F").Value)
            .TxtPrecoUnit.Text = Format(vPrecoVenda, "#,##0.00")
            If ConverterParaDouble(.TxtQtd.Text) <= 0 Then .TxtQtd.Text = "1"
            Call AtualizarSubtotalItem
        End If
    End With
End Sub

Sub AtualizarSubtotalItem()
    With FormVendas
        Dim preco As Double, qtd As Double, subtotal As Double
        preco = ConverterParaDouble(.TxtPrecoUnit.Text)
        qtd = ConverterParaDouble(.TxtQtd.Text)
        subtotal = preco * qtd
        .TxtSubtotalItem.Text = Format(subtotal, "R$ #,##0.00")
    End With
End Sub

Sub AdicionarItem()
    With FormVendas
        If Trim(.CboProduto.Text) = "" Then
            MsgBox "Selecione ou digite um produto!", vbExclamation, "Item Inválido"
            .CboProduto.SetFocus
            Exit Sub
        End If
        
        Dim preco As Double, qtd As Double
        preco = ConverterParaDouble(.TxtPrecoUnit.Text)
        qtd = ConverterParaDouble(.TxtQtd.Text)
        
        If preco <= 0 Then
            MsgBox "Preço unitário inválido!", vbExclamation, "Preço Inválido"
            .TxtPrecoUnit.SetFocus
            Exit Sub
        End If
        
        If qtd <= 0 Then
            MsgBox "Informe uma quantidade maior que zero!", vbExclamation, "Quantidade Inválida"
            .TxtQtd.SetFocus
            Exit Sub
        End If
        
        Dim strProd As String, idProd As String, descProd As String
        strProd = Trim(.CboProduto.Text)
        
        Dim p1 As Long, p2 As Long
        p1 = InStrRev(strProd, "(")
        p2 = InStrRev(strProd, ")")
        
        If p1 > 0 And p2 > p1 Then
            idProd = mid(strProd, p1 + 1, p2 - p1 - 1)
            descProd = Trim(Left(strProd, p1 - 1))
        Else
            descProd = strProd
            Dim celP As Range
            Set celP = PlanProdutos.Range("C:C").Find(What:=descProd, LookIn:=xlValues, LookAt:=xlWhole)
            If Not celP Is Nothing Then
                idProd = PlanProdutos.Cells(celP.Row, "A").Text
            Else
                idProd = "0"
            End If
        End If
        
        Dim subtotal As Double
        subtotal = preco * qtd
        
        Dim itemIdx As Long
        If vItemIndexEmEdicao >= 0 And vItemIndexEmEdicao < .LstItens.ListCount Then
            itemIdx = vItemIndexEmEdicao
        Else
            .LstItens.AddItem
            itemIdx = .LstItens.ListCount - 1
            .LstItens.List(itemIdx, 0) = Format(itemIdx + 1, "00")
        End If
        
        .LstItens.List(itemIdx, 1) = idProd
        .LstItens.List(itemIdx, 2) = descProd
        .LstItens.List(itemIdx, 3) = Format(preco, "R$ #,##0.00")
        .LstItens.List(itemIdx, 4) = Format(qtd, "0.00")
        .LstItens.List(itemIdx, 5) = Format(subtotal, "R$ #,##0.00")
        
        Call LimparCamposItem
        Call RecalcularTotaisVenda
        .CboProduto.SetFocus
    End With
End Sub

Sub RemoverItem()
    With FormVendas
        If .LstItens.ListIndex = -1 Then
            MsgBox "Selecione um item no carrinho para remover!", vbExclamation, "Remover Item"
            Exit Sub
        End If
        
        Dim idx As Long
        idx = .LstItens.ListIndex
        .LstItens.RemoveItem idx
        
        Dim i As Long
        For i = 0 To .LstItens.ListCount - 1
            .LstItens.List(i, 0) = Format(i + 1, "00")
        Next i
        
        If .LstItens.ListCount = 0 Then
            .BtRemoverItem.Enabled = False
        End If
        
        Call LimparCamposItem
        Call RecalcularTotaisVenda
    End With
End Sub

Sub CarregarItemParaEdicao()
    With FormVendas
        If .LstItens.ListIndex = -1 Then Exit Sub
        
        vItemIndexEmEdicao = .LstItens.ListIndex
        
        .bBloqueiaEventos = True
        Dim desc As String, precoStr As String, qtdStr As String, idProd As String
        idProd = .LstItens.List(vItemIndexEmEdicao, 1)
        desc = .LstItens.List(vItemIndexEmEdicao, 2)
        precoStr = Replace(.LstItens.List(vItemIndexEmEdicao, 3), "R$", "")
        qtdStr = .LstItens.List(vItemIndexEmEdicao, 4)
        
        .CboProduto.Text = desc & " (" & idProd & ")"
        .TxtPrecoUnit.Text = Trim(precoStr)
        .TxtQtd.Text = Trim(qtdStr)
        .bBloqueiaEventos = False
        
        Call AtualizarSubtotalItem
        
        .BtAdicionarItem.Caption = "ATUALIZAR"
        .BtAdicionarItem.BackColor = 32768
        .TxtQtd.SetFocus
    End With
End Sub

Sub AdicionarPagamentoLista()
    With FormVendas
        Dim totLiquido As Double
        totLiquido = ConverterParaDouble(.TxtTotalLiquido.Text)
        If totLiquido <= 0 Then
            MsgBox "Adicione pelo menos um item à venda antes de lançar os pagamentos!", vbExclamation, "Venda Vazia"
            .CboProduto.SetFocus
            Exit Sub
        End If
        
        Dim fp As String
        fp = Trim(.CboFormaPagto.Text)
        If fp = "" Then
            MsgBox "Selecione a Forma de Pagamento!", vbExclamation, "Pagamento"
            .CboFormaPagto.SetFocus
            Exit Sub
        End If
        
        Dim jaPago As Double, restante As Double, vlrParte As Double
        jaPago = SomarPagamentosLancados()
        restante = Round(totLiquido - jaPago, 2)
        vlrParte = Round(ConverterParaDouble(.TxtValorPagto.Text), 2)
        
        If vlrParte <= 0 Then
            MsgBox "Informe um valor válido maior que zero para esta forma de pagamento!", vbExclamation, "Valor Inválido"
            .TxtValorPagto.SetFocus
            Exit Sub
        End If
        
        If vlrParte > restante + 0.02 Then
            MsgBox "O valor informado (" & Format(vlrParte, "R$ #,##0.00") & ") ultrapassa o saldo restante da venda (" & Format(restante, "R$ #,##0.00") & ")." & vbCrLf & vbCrLf & _
                   "Ajuste o valor para no máximo " & Format(restante, "R$ #,##0.00") & ".", vbExclamation, "Valor Excedente"
            .TxtValorPagto.Text = Format(restante, "#,##0.00")
            .TxtValorPagto.SetFocus
            Exit Sub
        End If
        
        If Abs(vlrParte - restante) <= 0.02 Then vlrParte = restante
        
        Dim strParc As String
        strParc = LimparParcelasTexto(.CboParcelas.Text)
        
        Dim taxaPct As Double, taxaRS As Double, liqParte As Double
        taxaPct = ConverterParaDouble(.TxtTaxaCartao.Text) / 100
        If taxaPct < 0 Then taxaPct = 0#
        taxaRS = Round(vlrParte * taxaPct, 2)
        liqParte = Round(vlrParte - taxaRS, 2)
        
        Dim strNFe As String
        strNFe = IIf(.ChkComNFe.Value = True, "Sim", "Não")
        
        Dim idx As Long
        .LstPagamentos.AddItem
        idx = .LstPagamentos.ListCount - 1
        .LstPagamentos.List(idx, 0) = Format(idx + 1, "00")
        .LstPagamentos.List(idx, 1) = fp
        .LstPagamentos.List(idx, 2) = Format(vlrParte, "R$ #,##0.00")
        .LstPagamentos.List(idx, 3) = strParc
        .LstPagamentos.List(idx, 4) = Format(taxaPct, "0.00%")
        .LstPagamentos.List(idx, 5) = Format(taxaRS, "R$ #,##0.00")
        .LstPagamentos.List(idx, 6) = Format(liqParte, "R$ #,##0.00")
        .LstPagamentos.List(idx, 7) = strNFe
        
        ' Registra o repasse vinculado a esta parcela e zera o repasse ativo para a próxima
        If idx + 1 <= 50 Then gRepassesPagto(idx + 1) = gRepasseAtivo
        gQtdRepassesPagto = .LstPagamentos.ListCount
        gRepasseAtivo = 0#
        
        ' Prepara automaticamente a próxima parcela com o restante (ex: pagou PIX -> sugere Cartão de Crédito com restante!)
        Dim novoRestante As Double
        novoRestante = Round(totLiquido - SomarPagamentosLancados(), 2)
        If novoRestante < 0 Then novoRestante = 0#
        gBasePagtoSemRepasse = novoRestante
        
        .bBloqueiaEventos = True
        .ChkRepassarTaxa.Value = False
        .TxtValorPagto.Text = Format(novoRestante, "#,##0.00")
        If novoRestante > 0 And InStr(1, fp, "PIX", vbTextCompare) > 0 Then
            .CboFormaPagto.Text = "Cartão de Crédito"
            .bBloqueiaEventos = False
            Call FormaPagtoAlterada
            Exit Sub
        End If
        .bBloqueiaEventos = False
        
        Call AtualizarPrevisaoPagamentos
    End With
End Sub

Sub RemoverPagamentoLista()
    With FormVendas
        If .LstPagamentos.ListIndex = -1 Then
            MsgBox "Selecione uma linha na lista de pagamentos para remover!", vbExclamation, "Remover Pagamento"
            Exit Sub
        End If
        
        Dim idx As Long
        idx = .LstPagamentos.ListIndex
        .LstPagamentos.RemoveItem idx
        
        Dim kShift As Long
        For kShift = idx + 1 To gQtdRepassesPagto - 1
            If kShift + 1 <= 50 Then gRepassesPagto(kShift) = gRepassesPagto(kShift + 1)
        Next kShift
        If gQtdRepassesPagto > 0 And gQtdRepassesPagto <= 50 Then gRepassesPagto(gQtdRepassesPagto) = 0#
        gQtdRepassesPagto = .LstPagamentos.ListCount
        gRepasseAtivo = 0#
        
        Dim i As Long
        For i = 0 To .LstPagamentos.ListCount - 1
            .LstPagamentos.List(i, 0) = Format(i + 1, "00")
        Next i
        
        If .LstPagamentos.ListCount = 0 Then
            .BtRemoverPagto.Enabled = False
        End If
        
        .bBloqueiaEventos = True
        .ChkRepassarTaxa.Value = False
        .bBloqueiaEventos = False
        Call AtualizarCampoAcrescimo
        Call RecalcularTotaisVenda
    End With
End Sub

Sub RecalcularTotaisVenda()
    With FormVendas
        Dim totBruto As Double, i As Long
        totBruto = 0#
        
        For i = 0 To .LstItens.ListCount - 1
            totBruto = totBruto + ConverterParaDouble(.LstItens.List(i, 5))
        Next i
        
        .TxtTotalBruto.Text = Format(totBruto, "R$ #,##0.00")
        
        Dim descVal As Double, acrescVal As Double
        descVal = ConverterParaDouble(.TxtDesconto.Text)
        If descVal > totBruto Then descVal = totBruto
        acrescVal = Round(SomarRepassesLancados() + gRepasseAtivo, 2)
        .bBloqueiaEventos = True
        .TxtAcrescimo.Text = Format(acrescVal, "R$ #,##0.00")
        .bBloqueiaEventos = False
        
        ' Se Repassar Taxa estiver marcado em modo único e itens mudaram, recalcula o repasse sobre (Bruto - Desconto)
        If Not bEmRecalculoRepasse And .ChkRepassarTaxa.Value = True And .LstPagamentos.ListCount = 0 Then
            gBasePagtoSemRepasse = Round(totBruto - descVal, 2)
            If gBasePagtoSemRepasse < 0 Then gBasePagtoSemRepasse = 0#
            Call AplicarRepasseTaxaCliente
            Exit Sub
        End If
        
        Dim totLiquido As Double
        totLiquido = Round(totBruto - descVal + acrescVal, 2)
        If totLiquido < 0 Then totLiquido = 0#
        .TxtTotalLiquido.Text = Format(totLiquido, "R$ #,##0.00")
        
        ' Atualiza automaticamente o valor sugerido do próximo pagamento com o saldo restante
        Dim jaPago As Double, restante As Double
        jaPago = SomarPagamentosLancados()
        restante = Round(totLiquido - jaPago, 2)
        If restante < 0 Then restante = 0#
        
        If Not bEmRecalculoRepasse And Not .ChkRepassarTaxa.Value Then
            gBasePagtoSemRepasse = restante
            .bBloqueiaEventos = True
            .TxtValorPagto.Text = Format(restante, "#,##0.00")
            .bBloqueiaEventos = False
        End If
        
        Call AtualizarPrevisaoPagamentos
    End With
End Sub

Sub AtualizarPrevisaoPagamentos()
    With FormVendas
        Dim totLiquido As Double
        totLiquido = ConverterParaDouble(.TxtTotalLiquido.Text)
        
        Dim somaPago As Double, somaTaxaRS As Double, somaLiqRec As Double
        Dim somaSemNFe As Double, somaComNFe As Double
        Dim descResumo As String
        Dim i As Long
        
        somaPago = 0#: somaTaxaRS = 0#: somaLiqRec = 0#
        somaSemNFe = 0#: somaComNFe = 0#
        descResumo = ""
        
        If .LstPagamentos.ListCount > 0 Then
            For i = 0 To .LstPagamentos.ListCount - 1
                Dim pValor As Double, pTaxaRS As Double, pLiq As Double, pNFe As String, pForma As String, pParc As String
                pForma = .LstPagamentos.List(i, 1)
                pValor = ConverterParaDouble(.LstPagamentos.List(i, 2))
                pParc = .LstPagamentos.List(i, 3)
                pTaxaRS = ConverterParaDouble(.LstPagamentos.List(i, 5))
                pLiq = ConverterParaDouble(.LstPagamentos.List(i, 6))
                pNFe = UCase(Trim(.LstPagamentos.List(i, 7)))
                
                somaPago = somaPago + pValor
                somaTaxaRS = somaTaxaRS + pTaxaRS
                somaLiqRec = somaLiqRec + pLiq
                
                If pNFe = "SIM" Then
                    somaComNFe = somaComNFe + pValor
                Else
                    somaSemNFe = somaSemNFe + pValor
                End If
                
                If descResumo <> "" Then descResumo = descResumo & " + "
                descResumo = descResumo & pForma & " (" & Format(pValor, "R$ #,##0.00") & IIf(pParc <> "1x", " " & pParc, "") & ")"
            Next i
            
            Dim restante As Double
            restante = Round(totLiquido - somaPago, 2)
            .TxtRestante.Text = "Restante: " & Format(restante, "R$ #,##0.00")
            On Error Resume Next
            If Abs(restante) <= 0.02 Then
                .TxtRestante.ForeColor = 24608 ' Verde escuro
            Else
                .TxtRestante.ForeColor = 255   ' Vermelho/alerta
            End If
            On Error GoTo 0
            
            Dim taxaEfetiva As Double
            If somaPago > 0 Then taxaEfetiva = somaTaxaRS / somaPago Else taxaEfetiva = 0#
            .TxtTaxaRS.Text = Format(somaTaxaRS, "R$ #,##0.00") & " (" & Format(taxaEfetiva, "0.00%") & ")"
            .TxtValorReceber.Text = Format(somaLiqRec, "R$ #,##0.00")
            .TxtSegResumo.Text = "Sem NF-e/Taxa: " & Format(somaSemNFe, "R$ #,##0.00") & " | Base NF-e: " & Format(somaComNFe, "R$ #,##0.00")
            .TxtValorParcela.Text = descResumo
        Else
            ' Modo rápido (1 pagamento): simula direto sobre o Total Líquido
            Dim taxaPct As Double
            taxaPct = ConverterParaDouble(.TxtTaxaCartao.Text) / 100
            If taxaPct < 0 Then taxaPct = 0#
            
            somaTaxaRS = Round(totLiquido * taxaPct, 2)
            somaLiqRec = Round(totLiquido - somaTaxaRS, 2)
            
            If .ChkComNFe.Value = True Then
                somaComNFe = totLiquido
                somaSemNFe = 0#
            Else
                somaSemNFe = totLiquido
                somaComNFe = 0#
            End If
            
            Dim numParc As Long
            numParc = 1
            If .CboParcelas.Enabled And .CboParcelas.ListIndex >= 0 Then
                Dim strP As String
                strP = .CboParcelas.Text
                If InStr(strP, "x") > 0 Then
                    numParc = val(Left(strP, InStr(strP, "x") - 1))
                    If numParc < 1 Then numParc = 1
                End If
            End If
            
            .TxtRestante.Text = "Pagamento Único (100%)"
            On Error Resume Next
            .TxtRestante.ForeColor = &H800000
            On Error GoTo 0
            .TxtTaxaRS.Text = Format(somaTaxaRS, "R$ #,##0.00") & " (" & Format(taxaPct, "0.00%") & ")"
            .TxtValorReceber.Text = Format(somaLiqRec, "R$ #,##0.00")
            .TxtSegResumo.Text = "Sem NF-e/Taxa: " & Format(somaSemNFe, "R$ #,##0.00") & " | Base NF-e: " & Format(somaComNFe, "R$ #,##0.00")
            If numParc > 1 And totLiquido > 0 Then
                .TxtValorParcela.Text = Format(totLiquido / numParc, "R$ #,##0.00") & " (" & numParc & "x) — " & .CboFormaPagto.Text
            ElseIf totLiquido > 0 Then
                .TxtValorParcela.Text = .CboFormaPagto.Text & " — " & Format(totLiquido, "R$ #,##0.00")
            Else
                .TxtValorParcela.Text = "Aguardando itens..."
            End If
        End If
    End With
End Sub

Sub FinalizarVenda()
    With FormVendas
        If Trim(.CboCliente.Text) = "" Then
            MsgBox "Selecione ou digite o Cliente para finalizar a venda!", vbExclamation, "Finalizar Venda"
            .CboCliente.SetFocus
            Exit Sub
        End If
        
        If .LstItens.ListCount = 0 Then
            MsgBox "Adicione pelo menos um item ao carrinho antes de finalizar!", vbExclamation, "Carrinho Vazio"
            .CboProduto.SetFocus
            Exit Sub
        End If
        
        If Not IsDate(Trim(.TxtData.Text)) Or Len(Trim(.TxtData.Text)) < 8 Then
            MsgBox "Informe uma Data válida no formato dd/mm/aaaa!", vbExclamation, "Data Inválida"
            .TxtData.SetFocus
            Exit Sub
        End If
        Dim dtVenda As Date
        dtVenda = CDate(Trim(.TxtData.Text))
        
        Dim totBruto As Double, totDesc As Double, totLiq As Double
        totBruto = ConverterParaDouble(.TxtTotalBruto.Text)
        totDesc = ConverterParaDouble(.TxtDesconto.Text)
        totLiq = Round(ConverterParaDouble(.TxtTotalLiquido.Text), 2)
        
        ' Se o usuário iniciou pagamentos divididos e deixou saldo restante, oferece completar ou pede ajuste
        If .LstPagamentos.ListCount > 0 Then
            Dim somaJa As Double, faltante As Double
            somaJa = SomarPagamentosLancados()
            faltante = Round(totLiq - somaJa, 2)
            
            If faltante > 0.02 Then
                Dim fpAtual As String, vlrCampo As Double
                fpAtual = Trim(.CboFormaPagto.Text)
                vlrCampo = Round(ConverterParaDouble(.TxtValorPagto.Text), 2)
                If fpAtual <> "" And Abs(vlrCampo - faltante) <= 0.02 Then
                    If MsgBox("Falta lançar " & Format(faltante, "R$ #,##0.00") & " na lista de pagamentos." & vbCrLf & vbCrLf & _
                              "Deseja adicionar esse restante em [" & fpAtual & " " & LimparParcelasTexto(.CboParcelas.Text) & "] agora?", _
                              vbQuestion + vbYesNo, "Completar Pagamento") = vbYes Then
                        Call AdicionarPagamentoLista
                    Else
                        Exit Sub
                    End If
                Else
                    MsgBox "A soma dos pagamentos lançados (" & Format(somaJa, "R$ #,##0.00") & ") ainda é menor que o Total da Venda (" & Format(totLiq, "R$ #,##0.00") & ")." & vbCrLf & _
                           "Restante: " & Format(faltante, "R$ #,##0.00") & ". Clique em '+ ADD PGTO' para completar.", vbExclamation, "Pagamento Incompleto"
                    .TxtValorPagto.SetFocus
                    Exit Sub
                End If
            ElseIf faltante < -0.02 Then
                MsgBox "A soma dos pagamentos lançados (" & Format(somaJa, "R$ #,##0.00") & ") ultrapassa o Total da Venda (" & Format(totLiq, "R$ #,##0.00") & "). Remova ou ajuste os pagamentos.", vbExclamation, "Valor Divergente"
                Exit Sub
            End If
        Else
            If .CboFormaPagto.ListIndex = -1 Then
                MsgBox "Selecione a Forma de Pagamento!", vbExclamation, "Finalizar Venda"
                .CboFormaPagto.SetFocus
                Exit Sub
            End If
        End If
        
        ' Monta array padronizado dos pagamentos (1 ou N partes)
        Dim nPagtos As Long
        Dim arrForma() As String, arrParc() As String, arrNFe() As String
        Dim arrValor() As Double, arrTaxaPct() As Double, arrTaxaRS() As Double, arrLiq() As Double
        Dim k As Long
        
        If .LstPagamentos.ListCount > 0 Then
            nPagtos = .LstPagamentos.ListCount
            ReDim arrForma(1 To nPagtos)
            ReDim arrParc(1 To nPagtos)
            ReDim arrNFe(1 To nPagtos)
            ReDim arrValor(1 To nPagtos)
            ReDim arrTaxaPct(1 To nPagtos)
            ReDim arrTaxaRS(1 To nPagtos)
            ReDim arrLiq(1 To nPagtos)
            
            For k = 1 To nPagtos
                arrForma(k) = .LstPagamentos.List(k - 1, 1)
                arrValor(k) = Round(ConverterParaDouble(.LstPagamentos.List(k - 1, 2)), 2)
                arrParc(k) = .LstPagamentos.List(k - 1, 3)
                arrTaxaPct(k) = ConverterParaDouble(.LstPagamentos.List(k - 1, 4)) / 100
                arrTaxaRS(k) = Round(ConverterParaDouble(.LstPagamentos.List(k - 1, 5)), 2)
                arrLiq(k) = Round(ConverterParaDouble(.LstPagamentos.List(k - 1, 6)), 2)
                arrNFe(k) = .LstPagamentos.List(k - 1, 7)
            Next k
        Else
            nPagtos = 1
            ReDim arrForma(1 To 1)
            ReDim arrParc(1 To 1)
            ReDim arrNFe(1 To 1)
            ReDim arrValor(1 To 1)
            ReDim arrTaxaPct(1 To 1)
            ReDim arrTaxaRS(1 To 1)
            ReDim arrLiq(1 To 1)
            
            arrForma(1) = Trim(.CboFormaPagto.Text)
            arrValor(1) = totLiq
            arrParc(1) = LimparParcelasTexto(.CboParcelas.Text)
            arrTaxaPct(1) = ConverterParaDouble(.TxtTaxaCartao.Text) / 100
            If arrTaxaPct(1) < 0 Then arrTaxaPct(1) = 0#
            arrTaxaRS(1) = Round(totLiq * arrTaxaPct(1), 2)
            arrLiq(1) = Round(totLiq - arrTaxaRS(1), 2)
            arrNFe(1) = IIf(.ChkComNFe.Value = True, "Sim", "Não")
        End If
        
        ' Consolida resumo fiscal/taxas para a venda
        Dim totTaxaRSSalvar As Double, liqReceberSalvar As Double
        Dim totSemNFe As Double, totComNFe As Double
        Dim formaConsolidada As String, parcConsolidada As String, detalhePagtos As String
        totTaxaRSSalvar = 0#: liqReceberSalvar = 0#
        totSemNFe = 0#: totComNFe = 0#
        formaConsolidada = "": parcConsolidada = "": detalhePagtos = ""
        
        For k = 1 To nPagtos
            totTaxaRSSalvar = Round(totTaxaRSSalvar + arrTaxaRS(k), 2)
            liqReceberSalvar = Round(liqReceberSalvar + arrLiq(k), 2)
            If UCase(Trim(arrNFe(k))) = "SIM" Then
                totComNFe = Round(totComNFe + arrValor(k), 2)
            Else
                totSemNFe = Round(totSemNFe + arrValor(k), 2)
            End If
            
            If nPagtos = 1 Then
                formaConsolidada = arrForma(k)
                parcConsolidada = arrParc(k)
            Else
                If formaConsolidada <> "" Then formaConsolidada = formaConsolidada & " + "
                formaConsolidada = formaConsolidada & arrForma(k)
                If parcConsolidada <> "" Then parcConsolidada = parcConsolidada & " / "
                parcConsolidada = parcConsolidada & arrParc(k)
            End If
            
            If detalhePagtos <> "" Then detalhePagtos = detalhePagtos & " | "
            detalhePagtos = detalhePagtos & arrForma(k) & " (" & arrParc(k) & "): " & Format(arrValor(k), "R$ #,##0.00") & _
                            " [" & IIf(arrTaxaRS(k) > 0, "Taxa " & Format(arrTaxaRS(k), "R$ #,##0.00") & " | ", "Sem Taxa | ") & _
                            IIf(UCase(arrNFe(k)) = "SIM", "Com NF-e", "Sem NF-e") & "]"
        Next k
        
        Dim taxaPctSalvar As Double
        If totLiq > 0 Then taxaPctSalvar = totTaxaRSSalvar / totLiq Else taxaPctSalvar = 0#
        
        Dim strCliente As String, idCli As String, nomeCli As String
        strCliente = Trim(.CboCliente.Text)
        Dim p1 As Long, p2 As Long
        p1 = InStrRev(strCliente, "(")
        p2 = InStrRev(strCliente, ")")
        If p1 > 0 And p2 > p1 Then
            idCli = Trim(mid(strCliente, p1 + 1, p2 - p1 - 1))
            nomeCli = Trim(Left(strCliente, p1 - 1))
        Else
            nomeCli = strCliente
            Dim celC As Range
            Set celC = PlanClientes.Range("B:B").Find(What:=nomeCli, LookIn:=xlValues, LookAt:=xlWhole)
            If Not celC Is Nothing Then
                idCli = celC.Offset(0, -1).Text
            Else
                idCli = "1"
            End If
        End If
        
        Dim idVenda As Long
        idVenda = val(.TxtIDVenda.Text)
        
        Dim opSalvar As String
        opSalvar = Trim(ModSeguranca.vNomeOperador)
        If opSalvar = "" Then opSalvar = "Recepção Geral"
        
        Dim msgConf As String
        msgConf = "Confirmar finalização da Venda Nº " & .TxtIDVenda.Text & "?" & vbCrLf & vbCrLf & _
                  "  Data da Venda: " & Format(dtVenda, "dd/mm/yyyy") & vbCrLf & _
                  "  Operador: " & opSalvar & vbCrLf & _
                  IIf(totDesc > 0, "  Desconto Comercial: - " & Format(totDesc, "R$ #,##0.00") & vbCrLf, "") & _
                  IIf(Round(SomarRepassesLancados() + gRepasseAtivo, 2) > 0, "  Juros / Repasse Cartão: + " & Format(Round(SomarRepassesLancados() + gRepasseAtivo, 2), "R$ #,##0.00") & vbCrLf, "") & _
                  "  Total Cliente: " & .TxtTotalLiquido.Text & vbCrLf & _
                  "  Pagamentos: " & formaConsolidada & vbCrLf & _
                  "  • Sem NF-e / Sem Taxa: " & Format(totSemNFe, "R$ #,##0.00") & vbCrLf & _
                  "  • Base Com NF-e: " & Format(totComNFe, "R$ #,##0.00") & vbCrLf & _
                  "  • Taxas Cartão: " & Format(totTaxaRSSalvar, "R$ #,##0.00") & vbCrLf & _
                  "  • Líquido a Receber: " & Format(liqReceberSalvar, "R$ #,##0.00")
        
        If MsgBox(msgConf, vbQuestion + vbYesNo, "Confirmar Venda") = vbNo Then Exit Sub
        
        ' 1) Gravar Cabeçalho na aba VENDAS (colunas A..Q)
        Dim linV As Long
        linV = PlanVendas.Cells(PlanVendas.Rows.Count, "A").End(xlUp).Row + 1
        
        PlanVendas.Cells(linV, "A").Value = idVenda
        PlanVendas.Cells(linV, "B").Value = dtVenda
        PlanVendas.Cells(linV, "B").NumberFormat = "dd/mm/yyyy"
        PlanVendas.Cells(linV, "C").Value = idCli
        PlanVendas.Cells(linV, "D").Value = nomeCli
        PlanVendas.Cells(linV, "E").Value = totBruto
        PlanVendas.Cells(linV, "F").Value = totDesc
        PlanVendas.Cells(linV, "G").Value = totLiq
        PlanVendas.Cells(linV, "H").Value = formaConsolidada
        PlanVendas.Cells(linV, "I").Value = "Concluída"
        PlanVendas.Cells(linV, "J").Value = parcConsolidada
        PlanVendas.Cells(linV, "K").Value = taxaPctSalvar
        PlanVendas.Cells(linV, "L").Value = liqReceberSalvar
        PlanVendas.Cells(linV, "M").Value = opSalvar
        PlanVendas.Cells(linV, "N").Value = detalhePagtos
        PlanVendas.Cells(linV, "O").Value = totSemNFe
        PlanVendas.Cells(linV, "P").Value = totComNFe
        Dim totAcrescSalvar As Double
        totAcrescSalvar = Round(SomarRepassesLancados() + gRepasseAtivo, 2)
        PlanVendas.Cells(linV, "Q").Value = totTaxaRSSalvar
        PlanVendas.Cells(linV, "R").Value = totAcrescSalvar
        PlanVendas.Cells(linV, "R").NumberFormat = "R$ #,##0.00"
        
        PlanVendas.Cells(linV, "K").NumberFormat = "0.00%"
        PlanVendas.Cells(linV, "L").NumberFormat = "R$ #,##0.00"
        PlanVendas.Cells(linV, "O").NumberFormat = "R$ #,##0.00"
        PlanVendas.Cells(linV, "P").NumberFormat = "R$ #,##0.00"
        PlanVendas.Cells(linV, "Q").NumberFormat = "R$ #,##0.00"
        
        ' 2) Gravar Pagamentos Segmentados na aba PAGAMENTOS_VENDA
        Dim wsPag As Worksheet
        Set wsPag = PlanPagamentosVenda()
        Dim linPag As Long, ultIDPag As Long
        ultIDPag = wsPag.Cells(wsPag.Rows.Count, "A").End(xlUp).Row - 1
        If ultIDPag < 0 Then ultIDPag = 0
        If ultIDPag > 0 Then
            Dim maxExisting As Long
            maxExisting = val(wsPag.Cells(wsPag.Rows.Count, "A").End(xlUp).Value)
            If maxExisting > ultIDPag Then ultIDPag = maxExisting
        End If
        
        For k = 1 To nPagtos
            linPag = wsPag.Cells(wsPag.Rows.Count, "A").End(xlUp).Row + 1
            ultIDPag = ultIDPag + 1
            wsPag.Cells(linPag, "A").Value = ultIDPag
            wsPag.Cells(linPag, "B").Value = idVenda
            wsPag.Cells(linPag, "C").Value = arrForma(k)
            wsPag.Cells(linPag, "D").Value = arrValor(k)
            wsPag.Cells(linPag, "E").Value = arrParc(k)
            wsPag.Cells(linPag, "F").Value = arrTaxaPct(k)
            wsPag.Cells(linPag, "G").Value = arrTaxaRS(k)
            wsPag.Cells(linPag, "H").Value = arrLiq(k)
            wsPag.Cells(linPag, "I").Value = arrNFe(k)
            
            wsPag.Cells(linPag, "D").NumberFormat = "R$ #,##0.00"
            wsPag.Cells(linPag, "F").NumberFormat = "0.00%"
            wsPag.Cells(linPag, "G").NumberFormat = "R$ #,##0.00"
            wsPag.Cells(linPag, "H").NumberFormat = "R$ #,##0.00"
        Next k
        
        ' 3) Gravar Itens na aba ITENS_VENDA
        Dim i As Long, linItem As Long, ultIDItem As Long
        ultIDItem = PlanItensVenda.Cells(PlanItensVenda.Rows.Count, "A").End(xlUp).Row - 1
        If ultIDItem < 0 Then ultIDItem = 0
        
        For i = 0 To .LstItens.ListCount - 1
            linItem = PlanItensVenda.Cells(PlanItensVenda.Rows.Count, "A").End(xlUp).Row + 1
            ultIDItem = ultIDItem + 1
            
            Dim idProd As String, descProd As String, prcItem As Double, qtdItem As Double, subItem As Double
            idProd = .LstItens.List(i, 1)
            descProd = .LstItens.List(i, 2)
            prcItem = ConverterParaDouble(.LstItens.List(i, 3))
            qtdItem = ConverterParaDouble(.LstItens.List(i, 4))
            subItem = ConverterParaDouble(.LstItens.List(i, 5))
            
            PlanItensVenda.Cells(linItem, "A").Value = ultIDItem
            PlanItensVenda.Cells(linItem, "B").Value = idVenda
            PlanItensVenda.Cells(linItem, "C").Value = idProd
            PlanItensVenda.Cells(linItem, "D").Value = descProd
            PlanItensVenda.Cells(linItem, "E").Value = prcItem
            PlanItensVenda.Cells(linItem, "F").Value = qtdItem
            PlanItensVenda.Cells(linItem, "G").Value = subItem
            
            PlanItensVenda.Cells(linItem, "E").NumberFormat = "R$ #,##0.00"
            PlanItensVenda.Cells(linItem, "G").NumberFormat = "R$ #,##0.00"
            Call BaixarEstoqueItemVenda(descProd, CLng(qtdItem))
        Next i
        
        ' 4) Comprovante PDF & Contrato
        Dim pergCupom As VbMsgBoxResult
        pergCupom = MsgBox("Venda Nº " & Format(idVenda, "0000") & " finalizada com sucesso por " & opSalvar & "!" & vbCrLf & vbCrLf & _
                           "Deseja emitir o Comprovante de Venda em PDF agora?", vbQuestion + vbYesNo, "Comprovante de Venda")
        If pergCupom = vbYes Then
            Call ModRelatorios.GerarComprovanteVendaPorID(idVenda)
        End If
        
        Dim pergContrato As VbMsgBoxResult
        pergContrato = MsgBox("Deseja emitir o Contrato de Prestação de Serviços (PDF / Excel) desta venda agora?", vbQuestion + vbYesNo, "Contrato do Cliente")
        If pergContrato = vbYes Then
            Call ModRelatorios.GerarContratoVendaPorID(idVenda)
        End If
        
        Dim pergFichas As VbMsgBoxResult
        pergFichas = MsgBox("Deseja abrir o Kit de Fichas / Termos (Anamnese, Uso de Imagem e TCLEs) desta venda agora?", vbQuestion + vbYesNo, "Fichas e Termos")
        If pergFichas = vbYes Then
            Call ModFichas.AbrirFichasParaVenda(idVenda)
        End If
        
        On Error Resume Next
        Call ModFinanceiro.AtualizarDemonstrativos
        Call ModDashboard.AtualizarDashboard
        On Error GoTo 0
        Call IniciarNovaVenda
    End With
End Sub






