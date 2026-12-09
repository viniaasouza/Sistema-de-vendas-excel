Attribute VB_Name = "ModFinanceiro"
Option Explicit
Option Compare Text
Public bAtualizandoFinanceiro As Boolean

' =============================================================================
' MÓDULO FINANCEIRO: GESTÃO DE DESPESAS, DRE E FLUXO DE CAIXA (SEGMENTAÇÃO NF-e)
' =============================================================================

Public Function PlanDespesas() As Worksheet
    On Error Resume Next
    Set PlanDespesas = ThisWorkbook.Sheets("DESPESAS")
    On Error GoTo 0
End Function

Public Function PlanDRE() As Worksheet
    On Error Resume Next
    Set PlanDRE = ThisWorkbook.Sheets("APURACAO_RESULTADOS")
    On Error GoTo 0
End Function

Public Function PlanFluxoCaixa() As Worksheet
    On Error Resume Next
    Set PlanFluxoCaixa = ThisWorkbook.Sheets("FLUXO_CAIXA")
    On Error GoTo 0
End Function

Private Function PlanPagamentosVenda() As Worksheet
    On Error Resume Next
    Set PlanPagamentosVenda = ThisWorkbook.Sheets("PAGAMENTOS_VENDA")
    On Error GoTo 0
End Function


Public Function PlanNotasAEmitir() As Worksheet
    On Error Resume Next
    Set PlanNotasAEmitir = ThisWorkbook.Sheets("NOTAS_A_EMITIR")
    On Error GoTo 0
End Function

Public Sub IrParaNotasAEmitir()
    If Not ModSeguranca.EhAdmin() Then
        If Not ModSeguranca.VerificarAutorizacaoAdmin("Acessar Fila de Notas Fiscais a Emitir (NF-e / NFS-e)") Then
            Exit Sub
        End If
    End If
    On Error Resume Next
    Call SincronizarNotasAEmitir
    Application.EnableEvents = False
    ThisWorkbook.Sheets("NOTAS_A_EMITIR").Visible = -1
    ThisWorkbook.Sheets("NOTAS_A_EMITIR").Activate
    Application.EnableEvents = True
    On Error GoTo 0
End Sub

Private Function SomenteDigitos(ByVal txt As String) As String
    Dim i As Long, ch As String, res As String
    res = ""
    For i = 1 To Len(txt)
        ch = mid$(txt, i, 1)
        If ch >= "0" And ch <= "9" Then res = res & ch
    Next i
    SomenteDigitos = res
End Function

Public Function ValidarCPF11(ByVal cpfTxt As String) As String
    Dim d As String, k As Long, i As Long, s As Long, r As Long, todosIguais As Boolean
    d = SomenteDigitos(cpfTxt)
    If Len(d) = 9 Or Len(d) = 10 Then d = Right$("00000000000" & d, 11)
    If Len(d) <> 11 Then Exit Function
    todosIguais = True
    For i = 2 To 11
        If mid$(d, i, 1) <> Left$(d, 1) Then
            todosIguais = False
            Exit For
        End If
    Next i
    If todosIguais Then Exit Function
    For k = 9 To 10
        s = 0
        For i = 1 To k
            s = s + CLng(mid$(d, i, 1)) * ((k + 2) - i)
        Next i
        r = (s * 10) Mod 11
        If r = 10 Then r = 0
        If r <> CLng(mid$(d, k + 1, 1)) Then Exit Function
    Next k
    ValidarCPF11 = d
End Function

Private Function JsonEscape(ByVal s As String) As String
    Dim res As String
    res = Replace(s, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCrLf, " ")
    res = Replace(res, vbCr, " ")
    res = Replace(res, vbLf, " ")
    res = Replace(res, vbTab, " ")
    JsonEscape = res
End Function

Private Function JsonExtractField(ByVal block As String, ByVal fieldName As String) As String
    Dim pat As String, p As Long, q1 As Long, q2 As Long, ch As String, val As String, i As Long
    pat = """" & fieldName & """"
    p = InStr(1, block, pat, vbTextCompare)
    If p = 0 Then Exit Function
    p = InStr(p + Len(pat), block, ":")
    If p = 0 Then Exit Function
    i = p + 1
    Do While i <= Len(block) And (mid$(block, i, 1) = " " Or mid$(block, i, 1) = vbTab)
        i = i + 1
    Loop
    If i > Len(block) Then Exit Function
    ch = mid$(block, i, 1)
    If ch = """" Then
        q1 = i + 1
        If LCase$(fieldName) = "pdf_b64" Then
            q2 = InStr(q1, block, """")
            If q2 > q1 Then
                JsonExtractField = mid$(block, q1, q2 - q1)
            End If
            Exit Function
        End If
        q2 = q1
        Do While q2 <= Len(block)
            If mid$(block, q2, 1) = """" And mid$(block, q2 - 1, 1) <> "\" Then Exit Do
            q2 = q2 + 1
        Loop
        JsonExtractField = Replace(mid$(block, q1, q2 - q1), "\""", """")
    Else
        q2 = i
        Do While q2 <= Len(block)
            ch = mid$(block, q2, 1)
            If ch = "," Or ch = "}" Or ch = "]" Then Exit Do
            q2 = q2 + 1
        Loop
        JsonExtractField = Trim$(mid$(block, i, q2 - i))
    End If
End Function

Private Sub SalvarBase64ParaArquivo(ByVal b64 As String, ByVal outPath As String)
    On Error GoTo ErrB64
    Dim dom As Object, el As Object, bytes() As Byte, stm As Object
    Set dom = CreateObject("MSXML2.DOMDocument.6.0")
    Set el = dom.createElement("b64")
    el.DataType = "bin.base64"
    el.Text = b64
    bytes = el.nodeTypedValue
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1 ' adTypeBinary
    stm.Open
    stm.Write bytes
    stm.SaveToFile outPath, 2 ' adSaveCreateOverWrite
    stm.Close
ErrB64:
    On Error GoTo 0
End Sub

Public Sub SincronizarNotasAEmitir()
    Dim wsN As Worksheet
    Set wsN = PlanNotasAEmitir()
    If wsN Is Nothing Then Exit Sub

    Dim wsV As Worksheet, wsPag As Worksheet, wsIt As Worksheet, wsP As Worksheet, wsCli As Worksheet
    Set wsV = ThisWorkbook.Sheets("VENDAS")
    Set wsPag = PlanPagamentosVenda()
    Set wsIt = ThisWorkbook.Sheets("ITENS_VENDA")
    Set wsP = ThisWorkbook.Sheets("PRODUTOS_SERVICOS")
    Set wsCli = ThisWorkbook.Sheets("CLIENTES")

    On Error Resume Next
    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo FimSyncNotas

    ' 1) Preservar status e dados já lançados manualmente pelo Admin em NOTAS_A_EMITIR (A7:M...)
    Dim dictStatus As Object, dictNumNF As Object, dictDtNF As Object, dictObs As Object
    Set dictStatus = CreateObject("Scripting.Dictionary")
    Set dictNumNF = CreateObject("Scripting.Dictionary")
    Set dictDtNF = CreateObject("Scripting.Dictionary")
    Set dictObs = CreateObject("Scripting.Dictionary")

    Dim ultN As Long, r As Long, idExist As Long
    ultN = wsN.Cells(wsN.Rows.Count, "A").End(xlUp).Row
    For r = 7 To ultN
        idExist = val(wsN.Cells(r, "A").Value)
        If idExist > 0 Then
            dictStatus(idExist) = Trim(wsN.Cells(r, "J").Text)
            dictNumNF(idExist) = Trim(wsN.Cells(r, "K").Text)
            dictDtNF(idExist) = wsN.Cells(r, "L").Value
            dictObs(idExist) = Trim(wsN.Cells(r, "M").Text)
        End If
    Next r

    ' 2) Mapear CPF/E-mail de clientes e Tipo (Produto vs Serviço)
    Dim dictCliCPF As Object, dictCliEmail As Object, dictProdTipo As Object
    Set dictCliCPF = CreateObject("Scripting.Dictionary")
    Set dictCliEmail = CreateObject("Scripting.Dictionary")
    Set dictProdTipo = CreateObject("Scripting.Dictionary")

    Dim ultCli As Long
    ultCli = wsCli.Cells(wsCli.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ultCli
        Dim idC As Long
        idC = val(wsCli.Cells(r, "A").Value)
        If idC > 0 Then
            dictCliCPF(idC) = Trim(wsCli.Cells(r, "C").Text)
            dictCliEmail(idC) = Trim(wsCli.Cells(r, "E").Text)
        End If
    Next r

    Dim ultP As Long
    ultP = wsP.Cells(wsP.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ultP
        Dim idPr As Long
        idPr = val(wsP.Cells(r, "A").Value)
        If idPr > 0 Then
            dictProdTipo(idPr) = Trim(wsP.Cells(r, "B").Text)
        End If
    Next r

    ' 3) Mapear SOMENTE SERVICOS (Produtos sao ignorados conforme orientacao contabil!)
    Dim dictServTexto As Object, dictServValor As Object, dictProdValor As Object
    Set dictServTexto = CreateObject("Scripting.Dictionary")
    Set dictServValor = CreateObject("Scripting.Dictionary")
    Set dictProdValor = CreateObject("Scripting.Dictionary")

    Dim ultI As Long
    ultI = wsIt.Cells(wsIt.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ultI
        Dim idVI As Long, idPI As Long, descPI As String, qtdPI As Double, subPI As Double, tipoPI As String
        idVI = val(wsIt.Cells(r, "B").Value)
        If idVI > 0 Then
            idPI = val(wsIt.Cells(r, "C").Value)
            descPI = Trim(wsIt.Cells(r, "D").Text)
            qtdPI = ModFuncoes.ConverterParaDouble(wsIt.Cells(r, "F").Value)
            subPI = ModFuncoes.ConverterParaDouble(wsIt.Cells(r, "G").Value)
            If dictProdTipo.Exists(idPI) Then tipoPI = dictProdTipo(idPI) Else tipoPI = "Produto"

            If Left(UCase(tipoPI), 4) = "SERV" Then
                dictServValor(idVI) = dictServValor(idVI) + subPI
                Dim itemStr As String
                itemStr = IIf(qtdPI > 1, CStr(qtdPI) & "x ", "") & descPI
                If dictServTexto.Exists(idVI) Then
                    dictServTexto(idVI) = dictServTexto(idVI) & "; " & itemStr
                Else
                    dictServTexto(idVI) = itemStr
                End If
            Else
                dictProdValor(idVI) = dictProdValor(idVI) + subPI
            End If
        End If
    Next r

    ' 4) Mapear valores Com NF-e vs Sem NF-e por venda via PAGAMENTOS_VENDA (respeitando marcacao do PDV: Cartao e PIX QR Code!)
    Dim dictComNFe As Object, dictSemNFe As Object, dictFormaNFe As Object
    Set dictComNFe = CreateObject("Scripting.Dictionary")
    Set dictSemNFe = CreateObject("Scripting.Dictionary")
    Set dictFormaNFe = CreateObject("Scripting.Dictionary")

    If Not wsPag Is Nothing Then
        Dim ultPag As Long
        ultPag = wsPag.Cells(wsPag.Rows.Count, "A").End(xlUp).Row
        For r = 2 To ultPag
            Dim idVP As Long, fpP As String, vlrP As Double, parcP As String, nfeP As String
            idVP = val(wsPag.Cells(r, "B").Value)
            If idVP > 0 Then
                fpP = Trim(wsPag.Cells(r, "C").Text)
                vlrP = ModFuncoes.ConverterParaDouble(wsPag.Cells(r, "D").Value)
                parcP = Trim(wsPag.Cells(r, "E").Text)
                nfeP = UCase(Trim(wsPag.Cells(r, "I").Text))
                If nfeP = "SIM" Then
                    dictComNFe(idVP) = dictComNFe(idVP) + vlrP
                    Dim parteTxt As String
                    parteTxt = fpP & " (" & parcP & "): " & Format(vlrP, "R$ #,##0.00")
                    If dictFormaNFe.Exists(idVP) Then
                        dictFormaNFe(idVP) = dictFormaNFe(idVP) & " + " & parteTxt
                    Else
                        dictFormaNFe(idVP) = parteTxt
                    End If
                Else
                    dictSemNFe(idVP) = dictSemNFe(idVP) + vlrP
                End If
            End If
        Next r
    End If

    ' 5) Limpar corpo antigo e reescrever apenas vendas de SERVICO com pagamento Com NF-e
    If ultN >= 7 Then
        wsN.Range("A7:M" & ultN + 5).ClearContents
        wsN.Range("A7:M" & ultN + 5).Interior.ColorIndex = xlNone
        wsN.Range("A7:M" & ultN + 5).Borders.LineStyle = xlNone
    End If

    Dim ultV As Long, linDest As Long, qtdSemCPF As Long
    ultV = wsV.Cells(wsV.Rows.Count, "A").End(xlUp).Row
    linDest = 7
    qtdSemCPF = 0

    For r = ultV To 2 Step -1
        Dim idV As Long
        idV = val(wsV.Cells(r, "A").Value)
        If idV > 0 Then
            Dim baseNF As Double, semNF As Double, formaNFStr As String
            If dictComNFe.Exists(idV) Or dictSemNFe.Exists(idV) Then
                baseNF = dictComNFe(idV)
                semNF = dictSemNFe(idV)
                formaNFStr = IIf(dictFormaNFe.Exists(idV), dictFormaNFe(idV), "-")
            Else
                baseNF = ModFuncoes.ConverterParaDouble(wsV.Cells(r, "P").Value)
                semNF = ModFuncoes.ConverterParaDouble(wsV.Cells(r, "O").Value)
                formaNFStr = Trim(wsV.Cells(r, "H").Text) & " (" & Trim(wsV.Cells(r, "J").Text) & ")"
            End If

            Dim vServBruto As Double, vProdBruto As Double
            vServBruto = IIf(dictServValor.Exists(idV), dictServValor(idV), 0#)
            vProdBruto = IIf(dictProdValor.Exists(idV), dictProdValor(idV), 0#)

            Dim jaNaFila As Boolean, stAntigo As String
            jaNaFila = dictStatus.Exists(idV)
            stAntigo = IIf(jaNaFila, UCase(Trim(dictStatus(idV))), "")

            ' REGRA CONTABIL: apenas vendas com SERVICOS (produtos ignorados; mantem historico se ja Emitida/Cancelar NF!)
            If (baseNF > 0.005 And vServBruto > 0.005) Or (jaNaFila And (stAntigo = "EMITIDA" Or stAntigo = "CANCELAR NF!")) Then
                Dim stVenda As String, stNota As String
                stVenda = UCase(ModDashboard.RemoverAcentos(Trim(wsV.Cells(r, "I").Text)))

                If jaNaFila Then
                    stNota = dictStatus(idV)
                    If stNota = "" Then stNota = "Pendente"
                Else
                    stNota = "Pendente"
                End If

                If Left(stVenda, 6) <> "CONCLU" Then
                    If UCase(stNota) = "EMITIDA" Then
                        stNota = "Cancelar NF!"
                    Else
                        stNota = "Cancelada"
                    End If
                End If

                ' Se venda MISTA (Servico + Produto), desconta a parcela proporcional de produtos da base da NFS-e!
                Dim baseServNF As Double, prodAbatido As Double
                prodAbatido = 0#
                If vServBruto > 0.005 And vProdBruto > 0.005 And (vServBruto + vProdBruto) > 0# Then
                    baseServNF = Round(baseNF * (vServBruto / (vServBruto + vProdBruto)), 2)
                    prodAbatido = Round(baseNF - baseServNF, 2)
                ElseIf vServBruto > 0.005 Then
                    baseServNF = Round(baseNF, 2)
                Else
                    baseServNF = Round(baseNF, 2)
                End If

                Dim idCliV As Long, cpfV As String, cpfLimpo As String, emailV As String
                idCliV = val(wsV.Cells(r, "C").Value)
                cpfV = IIf(dictCliCPF.Exists(idCliV), dictCliCPF(idCliV), "")
                cpfLimpo = ValidarCPF11(cpfV)
                emailV = IIf(dictCliEmail.Exists(idCliV), dictCliEmail(idCliV), "")

                wsN.Cells(linDest, 1).Value = idV
                wsN.Cells(linDest, 2).Value = wsV.Cells(r, "B").Value
                wsN.Cells(linDest, 2).NumberFormat = "dd/mm/yyyy"
                wsN.Cells(linDest, 3).Value = "NFS-e (Serviço)"
                wsN.Cells(linDest, 4).Value = Trim(wsV.Cells(r, "D").Text)
                wsN.Cells(linDest, 5).NumberFormat = "@"
                If cpfLimpo <> "" Then
                    wsN.Cells(linDest, 5).Value = Left$(cpfLimpo, 3) & "." & mid$(cpfLimpo, 4, 3) & "." & mid$(cpfLimpo, 7, 3) & "-" & Right$(cpfLimpo, 2)
                Else
                    wsN.Cells(linDest, 5).Value = cpfV
                End If
                wsN.Cells(linDest, 6).Value = IIf(dictServTexto.Exists(idV), dictServTexto(idV), "-")
                wsN.Cells(linDest, 7).Value = baseServNF
                wsN.Cells(linDest, 7).NumberFormat = """R$ ""#,##0.00"
                wsN.Cells(linDest, 8).Value = formaNFStr
                wsN.Cells(linDest, 9).Value = Round(semNF + prodAbatido, 2)
                wsN.Cells(linDest, 9).NumberFormat = """R$ ""#,##0.00"
                wsN.Cells(linDest, 10).Value = stNota
                wsN.Cells(linDest, 11).NumberFormat = "@"
                If dictNumNF.Exists(idV) Then wsN.Cells(linDest, 11).Value = dictNumNF(idV)
                If dictDtNF.Exists(idV) Then
                    If Trim(CStr(dictDtNF(idV))) <> "" Then
                        wsN.Cells(linDest, 12).Value = dictDtNF(idV)
                        wsN.Cells(linDest, 12).NumberFormat = "dd/mm/yyyy"
                    End If
                End If
                Dim obsFinal As String
                obsFinal = ""
                If dictObs.Exists(idV) Then obsFinal = dictObs(idV)
                If obsFinal = "" Then obsFinal = emailV
                If prodAbatido > 0.005 And InStr(1, obsFinal, "Produtos abatidos", vbTextCompare) = 0 Then
                    If obsFinal <> "" Then obsFinal = obsFinal & " | "
                    obsFinal = obsFinal & "Produtos abatidos: R$ " & Format(prodAbatido, "#,##0.00")
                End If
                wsN.Cells(linDest, 13).Value = obsFinal

                With wsN.Range(wsN.Cells(linDest, 1), wsN.Cells(linDest, 13))
                    .Font.Name = "Segoe UI"
                    .Font.Size = 9
                    .VerticalAlignment = xlCenter
                    .Borders.LineStyle = 1
                    .Borders.Color = 14277081
                    If (linDest - 7) Mod 2 = 1 Then .Interior.Color = 16119285 Else .Interior.Color = 16777215
                End With
                wsN.Cells(linDest, 1).HorizontalAlignment = xlCenter
                wsN.Cells(linDest, 2).HorizontalAlignment = xlCenter
                wsN.Cells(linDest, 5).HorizontalAlignment = xlCenter
                wsN.Cells(linDest, 10).HorizontalAlignment = xlCenter
                wsN.Cells(linDest, 11).HorizontalAlignment = xlCenter
                wsN.Cells(linDest, 12).HorizontalAlignment = xlCenter
                wsN.Cells(linDest, 6).WrapText = True
                wsN.Cells(linDest, 8).WrapText = True
                wsN.Rows(linDest).RowHeight = 22

                ' Destaca CPF invalido ou vazio em notas Pendentes!
                If UCase(stNota) = "PENDENTE" And cpfLimpo = "" Then
                    qtdSemCPF = qtdSemCPF + 1
                    wsN.Cells(linDest, 5).Interior.Color = RGB(254, 226, 226)
                    wsN.Cells(linDest, 5).Font.Color = RGB(185, 28, 28)
                    wsN.Cells(linDest, 5).Font.Bold = True
                    If Trim(cpfV) = "" Then wsN.Cells(linDest, 5).Value = "(SEM CPF)"
                End If

                linDest = linDest + 1
            End If
        End If
    Next r

FimSyncNotas:
    On Error Resume Next
    wsN.Range("A4:B4").NumberFormat = "#,##0"" notas"""
    wsN.Range("C4:D4").NumberFormat = """R$ ""#,##0.00"
    wsN.Range("E4:F4").NumberFormat = "#,##0"" notas"""
    wsN.Range("G4:H4").NumberFormat = """R$ ""#,##0.00"
    wsN.Range("I4").Formula = "=COUNTIF(J7:J1000,""Cancelar NF!"")&"" cancelar | ""&""" & qtdSemCPF & " pendente(s) SEM CPF válido (Produtos desconsiderados)"""
    Application.EnableEvents = prevEvents
    On Error GoTo 0
End Sub

Public Sub EmitirNotasEmLote()
    If Not ModSeguranca.EhAdmin() Then
        If Not ModSeguranca.VerificarAutorizacaoAdmin("Emitir Notas Fiscais em Lote (Portal Nacional NFS-e)") Then Exit Sub
    End If

    Call SincronizarNotasAEmitir
    Dim wsN As Worksheet, wsCli As Worksheet, wsV As Worksheet
    Set wsN = PlanNotasAEmitir()
    Set wsCli = ThisWorkbook.Sheets("CLIENTES")
    Set wsV = ThisWorkbook.Sheets("VENDAS")
    If wsN Is Nothing Then Exit Sub

    ' Mapear email do cliente via VENDAS -> CLIENTES
    Dim dictEmailCli As Object, dictVendaCli As Object, r As Long
    Set dictEmailCli = CreateObject("Scripting.Dictionary")
    Set dictVendaCli = CreateObject("Scripting.Dictionary")
    For r = 2 To wsCli.Cells(wsCli.Rows.Count, "A").End(xlUp).Row
        If val(wsCli.Cells(r, "A").Value) > 0 Then dictEmailCli(val(wsCli.Cells(r, "A").Value)) = Trim(wsCli.Cells(r, "E").Text)
    Next r
    For r = 2 To wsV.Cells(wsV.Rows.Count, "A").End(xlUp).Row
        If val(wsV.Cells(r, "A").Value) > 0 Then dictVendaCli(val(wsV.Cells(r, "A").Value)) = val(wsV.Cells(r, "C").Value)
    Next r

    Dim ultN As Long, qtdProntas As Long, qtdSemCPF As Long, totalProntas As Double, totalSemCPF As Double
    Dim itensJson As String, itensSemCpfJson As String
    Dim dictLinhaPorId As Object, dictSemTomador As Object
    Set dictLinhaPorId = CreateObject("Scripting.Dictionary")
    Set dictSemTomador = CreateObject("Scripting.Dictionary")
    ultN = wsN.Cells(wsN.Rows.Count, "A").End(xlUp).Row
    itensJson = "": itensSemCpfJson = ""
    qtdProntas = 0: qtdSemCPF = 0: totalProntas = 0#: totalSemCPF = 0#

    For r = 7 To ultN
        Dim idV As Long, stN As String, cpf11 As String
        idV = val(wsN.Cells(r, "A").Value)
        stN = UCase(Trim(wsN.Cells(r, "J").Text))
        If idV > 0 And stN = "PENDENTE" Then
            cpf11 = ValidarCPF11(wsN.Cells(r, "E").Text)
            Dim dtV As Date, dCompStr As String, nomeC As String, emailC As String, descS As String, vlrS As Double
            dtV = CDate(wsN.Cells(r, "B").Value)
            dCompStr = Format(dtV, "yyyy-mm-dd")
            nomeC = Trim(wsN.Cells(r, "D").Text)
            If dictVendaCli.Exists(idV) Then emailC = dictEmailCli(dictVendaCli(idV)) Else emailC = ""
            descS = Trim(wsN.Cells(r, "F").Text)
            vlrS = ModFuncoes.ConverterParaDouble(wsN.Cells(r, "G").Value)
            If vlrS > 0.005 Then
                Dim vStr As String, itemObj As String
                vStr = Replace(Format(vlrS, "0.00"), ",", ".")
                If cpf11 = "" Then
                    itemObj = "{""id_venda"":" & idV & _
                        ",""d_compet"":""" & dCompStr & """" & _
                        ",""toma_nome"":""" & JsonEscape(nomeC) & """" & _
                        ",""toma_cpf"":""""" & _
                        ",""desc_serv"":""" & JsonEscape(descS) & """" & _
                        ",""valor"":" & vStr & _
                        ",""sem_tomador"":true}"
                    If itensSemCpfJson <> "" Then itensSemCpfJson = itensSemCpfJson & ","
                    itensSemCpfJson = itensSemCpfJson & itemObj
                    dictLinhaPorId(CStr(idV)) = r
                    dictSemTomador(CStr(idV)) = True
                    qtdSemCPF = qtdSemCPF + 1
                    totalSemCPF = totalSemCPF + vlrS
                Else
                    itemObj = "{""id_venda"":" & idV & _
                        ",""d_compet"":""" & dCompStr & """" & _
                        ",""toma_nome"":""" & JsonEscape(nomeC) & """" & _
                        ",""toma_cpf"":""" & cpf11 & """" & _
                        ",""toma_email"":""" & JsonEscape(emailC) & """" & _
                        ",""desc_serv"":""" & JsonEscape(descS) & """" & _
                        ",""valor"":" & vStr & "}"
                    If itensJson <> "" Then itensJson = itensJson & ","
                    itensJson = itensJson & itemObj
                    dictLinhaPorId(CStr(idV)) = r
                    qtdProntas = qtdProntas + 1
                    totalProntas = totalProntas + vlrS
                End If
            End If
        End If
    Next r

    If qtdProntas = 0 And qtdSemCPF = 0 Then
        MsgBox "Nenhuma nota Pendente encontrada na fila!", vbInformation, "Nada para Emitir"
        Exit Sub
    End If

    Dim incluirSemCpf As Boolean
    incluirSemCpf = False
    If qtdSemCPF > 0 Then
        If MsgBox("Há " & qtdSemCPF & " nota(s) Pendente(s) SEM CPF válido (Total R$ " & Format(totalSemCPF, "#,##0.00") & ")." & vbCrLf & vbCrLf & _
                  "Deseja emitir essas notas como NOTA AVULSA (Tomador Não Identificado)?", _
                  vbQuestion + vbYesNo + vbDefaultButton2, "Notas sem CPF") = vbYes Then
            incluirSemCpf = True
        End If
    End If

    Dim sendJson As String, qtdEnvio As Long, totalEnvio As Double
    sendJson = itensJson
    qtdEnvio = qtdProntas
    totalEnvio = totalProntas
    If incluirSemCpf And itensSemCpfJson <> "" Then
        If sendJson <> "" Then sendJson = sendJson & ","
        sendJson = sendJson & itensSemCpfJson
        qtdEnvio = qtdEnvio + qtdSemCPF
        totalEnvio = totalEnvio + totalSemCPF
    End If

    If qtdEnvio = 0 Then
        MsgBox "Nenhuma nota selecionada para envio." & vbCrLf & _
               "Atualize o CPF na aba CLIENTES (col. C) e clique em [Atualizar Fila] ou opte por Nota Avulsa.", vbExclamation, "Envio Cancelado"
        Exit Sub
    End If

    If MsgBox("Prontas para emissão automática (Portal Nacional NFS-e):" & vbCrLf & _
              "• Notas com CPF: " & qtdProntas & " nota(s) — R$ " & Format(totalProntas, "#,##0.00") & vbCrLf & _
              "• Notas Avulsas (sem CPF): " & IIf(incluirSemCpf, qtdSemCPF & " nota(s) — R$ " & Format(totalSemCPF, "#,##0.00"), "0 (puladas)") & vbCrLf & _
              "• TOTAL DO LOTE: " & qtdEnvio & " nota(s) — R$ " & Format(totalEnvio, "#,##0.00") & vbCrLf & vbCrLf & _
              "Deseja enviar agora usando o Certificado A1 do servidor (192.168.0.10)?", _
              vbQuestion + vbYesNo, "Confirmar Emissão em Lote") = vbNo Then Exit Sub

    Dim bodyJson As String, urlApi As String
    urlApi = "http://192.168.0.10:3005/emitir_lote"
    bodyJson = "{""itens"":[" & sendJson & "]}"

    On Error GoTo ErrHttp
    Application.StatusBar = "Transmitindo lote NFS-e para Sefin Nacional (192.168.0.10)... Aguarde..."
    Dim http As Object, respText As String
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 10000, 15000, 30000, 300000
    http.Open "POST", urlApi, False
    http.setRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.send bodyJson
    Application.StatusBar = False

    If http.Status <> 200 Then
        MsgBox "Erro do servidor emissor (HTTP " & http.Status & "):" & vbCrLf & Left$(http.responseText, 600), vbCritical, "Erro na Emissão"
        Exit Sub
    End If
    respText = http.responseText

    Dim baseDir As String, outDir As String
    baseDir = ThisWorkbook.Path & "\Notas_Fiscais_Emitidas"
    If Dir(baseDir, vbDirectory) = "" Then MkDir baseDir
    outDir = baseDir & "\Auto_" & Format(Date, "yyyy-mm")
    If Dir(outDir, vbDirectory) = "" Then MkDir outDir

    Dim prevEv As Boolean
    prevEv = Application.EnableEvents
    Application.EnableEvents = False

    Dim partes() As String, idxP As Long, emitOk As Long, emitErr As Long, errLog As String
    partes = Split(respText, """id_venda"":")
    emitOk = 0: emitErr = 0: errLog = ""

    For idxP = 1 To UBound(partes)
        Dim seg As String, idResStr As String, kPos As Long, okFlag As String
        seg = partes(idxP)
        kPos = 1
        Do While kPos <= Len(seg) And mid$(seg, kPos, 1) >= "0" And mid$(seg, kPos, 1) <= "9"
            kPos = kPos + 1
        Loop
        idResStr = Left$(seg, kPos - 1)
        okFlag = LCase$(JsonExtractField("{""id_venda"":" & seg, "ok"))

        If okFlag = "true" And dictLinhaPorId.Exists(idResStr) Then
            Dim linAlvo As Long, numNF As String, dtEm As String, pdfB64 As String, pdfName As String, chaveAc As String
            linAlvo = dictLinhaPorId(idResStr)
            numNF = JsonExtractField(seg, "numero_nf")
            dtEm = JsonExtractField(seg, "data_emissao")
            pdfName = JsonExtractField(seg, "pdf_filename")
            pdfB64 = JsonExtractField(seg, "pdf_b64")
            chaveAc = JsonExtractField(seg, "chave_acesso")

            wsN.Cells(linAlvo, 10).Value = "Emitida"
            wsN.Cells(linAlvo, 11).NumberFormat = "@"
            wsN.Cells(linAlvo, 11).Value = numNF
            If Len(dtEm) = 10 Then
                wsN.Cells(linAlvo, 12).Value = DateSerial(CInt(Left$(dtEm, 4)), CInt(mid$(dtEm, 6, 2)), CInt(Right$(dtEm, 2)))
                wsN.Cells(linAlvo, 12).NumberFormat = "dd/mm/yyyy"
            End If
            Dim curObs As String
            curObs = Trim(wsN.Cells(linAlvo, 13).Text)
            If dictSemTomador.Exists(idResStr) Then
                If curObs <> "" Then curObs = curObs & " | "
                curObs = curObs & "Nota avulsa (sem CPF)"
            End If
            If chaveAc <> "" Then
                If curObs <> "" Then curObs = curObs & " | "
                curObs = curObs & "Chave: " & chaveAc
            End If
            If curObs <> "" Then wsN.Cells(linAlvo, 13).Value = curObs
            If pdfB64 <> "" And pdfName <> "" Then
                Call SalvarBase64ParaArquivo(pdfB64, outDir & "\" & pdfName)
            End If
            emitOk = emitOk + 1
        Else
            emitErr = emitErr + 1
            errLog = errLog & vbCrLf & "Venda #" & idResStr & ": " & Left$(JsonExtractField(seg, "error"), 180)
        End If
    Next idxP

    Application.EnableEvents = prevEv
    Call AtualizarDemonstrativos
    On Error Resume Next
    ThisWorkbook.Save
    On Error GoTo 0

    MsgBox "Lote concluído!" & vbCrLf & _
           "• Emitidas com sucesso: " & emitOk & vbCrLf & _
           "• Erros: " & emitErr & vbCrLf & _
           "• PDFs salvos em: " & outDir & _
           IIf(errLog <> "", vbCrLf & vbCrLf & "Detalhes:" & errLog, ""), _
           IIf(emitErr = 0, vbInformation, vbExclamation), "Emissão NFS-e em Lote"
    Exit Sub

ErrHttp:
    Application.StatusBar = False
    MsgBox "Não foi possível conectar ao servidor emissor (192.168.0.10:3005)." & vbCrLf & _
           "Erro: " & Err.Description, vbCritical, "Falha de Conexão"
End Sub

Public Sub AbrirPainelDespesas()
    If Not ModSeguranca.EhAdmin() Then
        If Not ModSeguranca.VerificarAutorizacaoAdmin("Acessar Painel de Despesas e Contas a Pagar") Then
            Exit Sub
        End If
    End If
    FormDespesas.Show
End Sub

Public Sub IrParaDRE()
    If Not ModSeguranca.EhAdmin() Then
        If Not ModSeguranca.VerificarAutorizacaoAdmin("Visualizar Apuração de Resultados (DRE)") Then
            Exit Sub
        End If
        ThisWorkbook.Sheets("APURACAO_RESULTADOS").Visible = -1
    End If
    On Error Resume Next
    Call AtualizarDemonstrativos
    Application.EnableEvents = False
    ThisWorkbook.Sheets("APURACAO_RESULTADOS").Visible = -1
    ThisWorkbook.Sheets("APURACAO_RESULTADOS").Activate
    Application.EnableEvents = True
    On Error GoTo 0
End Sub

Public Sub IrParaFluxoCaixa()
    If Not ModSeguranca.EhAdmin() Then
        If Not ModSeguranca.VerificarAutorizacaoAdmin("Visualizar Demonstrativo de Fluxo de Caixa") Then
            Exit Sub
        End If
        ThisWorkbook.Sheets("FLUXO_CAIXA").Visible = -1
    End If
    On Error Resume Next
    Call AtualizarDemonstrativos
    Application.EnableEvents = False
    ThisWorkbook.Sheets("FLUXO_CAIXA").Visible = -1
    ThisWorkbook.Sheets("FLUXO_CAIXA").Activate
    Application.EnableEvents = True
    On Error GoTo 0
End Sub

Public Sub IrParaAbaDespesas()
    If Not ModSeguranca.EhAdmin() Then
        If Not ModSeguranca.VerificarAutorizacaoAdmin("Visualizar Base de Dados de Despesas") Then
            Exit Sub
        End If
        ThisWorkbook.Sheets("DESPESAS").Visible = -1
    End If
    On Error Resume Next
    ThisWorkbook.Sheets("DESPESAS").Visible = -1
    ThisWorkbook.Sheets("DESPESAS").Activate
    On Error GoTo 0
End Sub

Public Function MapearGrupoDREPorCategoria(ByVal catFluxo As String) As String
    Dim c As String
    c = Trim(catFluxo)
    Select Case c
        Case "Gastos com produtos para venda"
            MapearGrupoDREPorCategoria = "4.1 (-) Custo das Mercadorias Vendidas"
        Case "Gastos com serviços prestados", "Gastos com serviços prestados ***"
            MapearGrupoDREPorCategoria = "4.2 (-) Custo dos Serviços Prestados"
        Case "Carnê de arrecadação - MEI", "DAS - Documento de Arrecadação Simples", "Outros tributos (impostos, taxas, etc.)"
            MapearGrupoDREPorCategoria = "2.2 (-) Impostos e Contribuições sobre vendas"
        Case "Gastos com juros e taxas bancos"
            MapearGrupoDREPorCategoria = "8.1 Despesas Financeiras"
        Case "Serviços contábeis"
            MapearGrupoDREPorCategoria = "11.1 Serviços de contabilidade"
        Case "Manutenção do veículo da empresa"
            MapearGrupoDREPorCategoria = "11.2 Manutenção de veículos"
        Case "Manutenção da empresa"
            MapearGrupoDREPorCategoria = "11.3 Manutenção da empresa"
        Case Else
            MapearGrupoDREPorCategoria = "6.2 Despesas Administrativas"
    End Select
End Function

Public Sub AtualizarDemonstrativos()
    If bAtualizandoFinanceiro Then Exit Sub
    On Error GoTo FimAtualizacao
    bAtualizandoFinanceiro = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    
    Dim wsD As Worksheet, wsDRE As Worksheet, wsFC As Worksheet
    Dim wsV As Worksheet, wsI As Worksheet, wsP As Worksheet, wsPag As Worksheet
    Set wsD = PlanDespesas()
    Set wsDRE = PlanDRE()
    Set wsFC = PlanFluxoCaixa()
    Set wsV = ThisWorkbook.Sheets("VENDAS")
    Set wsI = ThisWorkbook.Sheets("ITENS_VENDA")
    Set wsP = ThisWorkbook.Sheets("PRODUTOS_SERVICOS")
    Set wsPag = PlanPagamentosVenda()
    
    If wsD Is Nothing Or wsDRE Is Nothing Or wsFC Is Nothing Then GoTo FimAtualizacao
    
    ' 1. Ano Base
    Dim anoBase As Long
    anoBase = val(wsDRE.Range("E5").Value)
    If anoBase < 2000 Or anoBase > 2100 Then
        anoBase = Year(Date)
        wsDRE.Range("E5").Value = anoBase
    End If
    wsFC.Range("E5").Value = anoBase
    
    ' 2. Sincronizar colunas auxiliares em DESPESAS
    Dim ultD As Long, r As Long
    ultD = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ultD
        If Trim(wsD.Cells(r, "A").Text) <> "" Then
            If IsDate(wsD.Cells(r, "B").Value) Then
                wsD.Cells(r, "L").Value = Month(CDate(wsD.Cells(r, "B").Value))
                wsD.Cells(r, "M").Value = Year(CDate(wsD.Cells(r, "B").Value))
            End If
            If IsDate(wsD.Cells(r, "D").Value) And UCase(Trim(wsD.Cells(r, "J").Text)) = "PAGA" Then
                wsD.Cells(r, "N").Value = Month(CDate(wsD.Cells(r, "D").Value))
                wsD.Cells(r, "O").Value = Year(CDate(wsD.Cells(r, "D").Value))
            Else
                wsD.Cells(r, "N").Value = ""
                wsD.Cells(r, "O").Value = ""
            End If
        End If
    Next r
    
    ' 3. Mapear Produtos/Serviços -> Tipo e Custo
    Dim dictTipo As Object, dictCusto As Object
    Set dictTipo = CreateObject("Scripting.Dictionary")
    Set dictCusto = CreateObject("Scripting.Dictionary")
    
    Dim ultP As Long, idP As Long
    ultP = wsP.Cells(wsP.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ultP
        idP = val(wsP.Cells(r, "A").Value)
        If idP > 0 Then
            dictTipo(idP) = Trim(wsP.Cells(r, "B").Text)
            dictCusto(idP) = ModFuncoes.ConverterParaDouble(wsP.Cells(r, "D").Value)
        End If
    Next r
    
    ' 4. Mapear Pagamentos Segmentados (NF-e vs Sem NF-e & Taxas reais por venda)
    Dim dictPagComNF As Object, dictPagSemNF As Object, dictPagTaxa As Object
    Set dictPagComNF = CreateObject("Scripting.Dictionary")
    Set dictPagSemNF = CreateObject("Scripting.Dictionary")
    Set dictPagTaxa = CreateObject("Scripting.Dictionary")
    
    If Not wsPag Is Nothing Then
        Dim ultPag As Long
        ultPag = wsPag.Cells(wsPag.Rows.Count, "A").End(xlUp).Row
        For r = 2 To ultPag
            Dim idVPag As Long, pVlr As Double, pTax As Double, pNFe As String
            idVPag = val(wsPag.Cells(r, "B").Value)
            If idVPag > 0 Then
                pVlr = ModFuncoes.ConverterParaDouble(wsPag.Cells(r, "D").Value)
                pTax = ModFuncoes.ConverterParaDouble(wsPag.Cells(r, "G").Value)
                pNFe = UCase(Trim(wsPag.Cells(r, "I").Text))
                dictPagTaxa(idVPag) = dictPagTaxa(idVPag) + pTax
                If pNFe = "SIM" Then
                    dictPagComNF(idVPag) = dictPagComNF(idVPag) + pVlr
                Else
                    dictPagSemNF(idVPag) = dictPagSemNF(idVPag) + pVlr
                End If
            End If
        Next r
    End If
    
    ' 5. Mapear Vendas Concluídas no Ano Base
    Dim dictVendaMes As Object, dictVendaDesc As Object, dictVendaRatioNF As Object
    Set dictVendaMes = CreateObject("Scripting.Dictionary")
    Set dictVendaDesc = CreateObject("Scripting.Dictionary")
    Set dictVendaRatioNF = CreateObject("Scripting.Dictionary")
    
    Dim vProd(1 To 12) As Double, vServ(1 To 12) As Double
    Dim vDesc(1 To 12) As Double, vTaxa(1 To 12) As Double
    Dim vCMV(1 To 12) As Double, vCSP(1 To 12) As Double
    Dim vProdComNF(1 To 12) As Double, vProdSemNF(1 To 12) As Double
    Dim vServComNF(1 To 12) As Double, vServSemNF(1 To 12) As Double
    
    Dim ultV As Long, idV As Long, dtV As Date, mesV As Long, anoV As Long
    Dim stV As String, totLiq As Double, valRec As Double, descV As Double, taxaRS As Double
    ultV = wsV.Cells(wsV.Rows.Count, "A").End(xlUp).Row
    
    For r = 2 To ultV
        idV = val(wsV.Cells(r, "A").Value)
        stV = Trim(wsV.Cells(r, "I").Text)
        If idV > 0 And Left(UCase(stV), 6) = "CONCLU" Then
            If IsDate(wsV.Cells(r, "B").Value) Then
                dtV = CDate(wsV.Cells(r, "B").Value)
                mesV = Month(dtV)
                anoV = Year(dtV)
            Else
                mesV = Month(Date)
                anoV = anoBase
            End If
            
            If anoV = anoBase And mesV >= 1 And mesV <= 12 Then
                dictVendaMes(idV) = mesV
                descV = ModFuncoes.ConverterParaDouble(wsV.Cells(r, "F").Value)
                totLiq = ModFuncoes.ConverterParaDouble(wsV.Cells(r, "G").Value)
                valRec = ModFuncoes.ConverterParaDouble(wsV.Cells(r, "L").Value)
                If valRec <= 0 And totLiq > 0 Then valRec = totLiq
                dictVendaDesc(idV) = descV
                
                If dictPagComNF.Exists(idV) Or dictPagSemNF.Exists(idV) Then
                    Dim totPagV As Double, cNFV As Double
                    cNFV = dictPagComNF(idV)
                    totPagV = cNFV + dictPagSemNF(idV)
                    If totPagV > 0 Then
                        dictVendaRatioNF(idV) = cNFV / totPagV
                    Else
                        dictVendaRatioNF(idV) = 1#
                    End If
                    taxaRS = dictPagTaxa(idV)
                Else
                    Dim fpF As String
                    fpF = Trim(wsV.Cells(r, "H").Text)
                    If InStr(1, fpF, "PIX", vbTextCompare) > 0 Or InStr(1, fpF, "Dinheiro", vbTextCompare) > 0 Then
                        dictVendaRatioNF(idV) = 0#
                    Else
                        dictVendaRatioNF(idV) = 1#
                    End If
                    taxaRS = totLiq - valRec
                End If
                If taxaRS < 0 Then taxaRS = 0#
                
                vDesc(mesV) = vDesc(mesV) + descV
                vTaxa(mesV) = vTaxa(mesV) + Round(taxaRS, 2)
            End If
        End If
    Next r
    
    ' 6. Apurar Receita Bruta, CMV/CSP e alocação Com NF-e vs Sem NF-e por venda
    Dim dictVendaBrutoProd As Object, dictVendaBrutoServ As Object
    Set dictVendaBrutoProd = CreateObject("Scripting.Dictionary")
    Set dictVendaBrutoServ = CreateObject("Scripting.Dictionary")
    
    Dim ultI As Long, idVendaItem As Long, idProdItem As Long
    Dim qtdItem As Double, subItem As Double, custoUnit As Double, tipoItem As String
    ultI = wsI.Cells(wsI.Rows.Count, "A").End(xlUp).Row
    
    For r = 2 To ultI
        idVendaItem = val(wsI.Cells(r, "B").Value)
        If dictVendaMes.Exists(idVendaItem) Then
            mesV = dictVendaMes(idVendaItem)
            idProdItem = val(wsI.Cells(r, "C").Value)
            qtdItem = ModFuncoes.ConverterParaDouble(wsI.Cells(r, "F").Value)
            subItem = ModFuncoes.ConverterParaDouble(wsI.Cells(r, "G").Value)
            
            If dictTipo.Exists(idProdItem) Then
                tipoItem = dictTipo(idProdItem)
                custoUnit = dictCusto(idProdItem)
            Else
                tipoItem = "Produto"
                If qtdItem > 0 Then custoUnit = Round((subItem / qtdItem) * 0.6, 2) Else custoUnit = 0#
            End If
            
            If Left(UCase(tipoItem), 4) = "SERV" Then
                vServ(mesV) = vServ(mesV) + subItem
                vCSP(mesV) = vCSP(mesV) + Round(qtdItem * custoUnit, 2)
                dictVendaBrutoServ(idVendaItem) = dictVendaBrutoServ(idVendaItem) + subItem
            Else
                vProd(mesV) = vProd(mesV) + subItem
                vCMV(mesV) = vCMV(mesV) + Round(qtdItem * custoUnit, 2)
                dictVendaBrutoProd(idVendaItem) = dictVendaBrutoProd(idVendaItem) + subItem
            End If
        End If
    Next r
    
    ' Aloca receita líquida (após desconto da venda) em Com NF-e vs Sem NF-e para o Fluxo de Caixa
    Dim kId As Variant
    For Each kId In dictVendaMes.Keys
        mesV = dictVendaMes(kId)
        Dim bP As Double, bS As Double, bTot As Double, dV As Double, rNF As Double
        Dim netP As Double, netS As Double
        bP = dictVendaBrutoProd(kId)
        bS = dictVendaBrutoServ(kId)
        bTot = bP + bS
        dV = dictVendaDesc(kId)
        rNF = dictVendaRatioNF(kId)
        If rNF < 0# Then rNF = 0#
        If rNF > 1# Then rNF = 1#
        
        If bTot > 0 Then
            netP = bP - (dV * (bP / bTot))
            netS = bS - (dV * (bS / bTot))
        Else
            netP = 0#: netS = 0#
        End If
        
        vProdComNF(mesV) = vProdComNF(mesV) + Round(netP * rNF, 2)
        vProdSemNF(mesV) = vProdSemNF(mesV) + Round(netP * (1# - rNF), 2)
        vServComNF(mesV) = vServComNF(mesV) + Round(netS * rNF, 2)
        vServSemNF(mesV) = vServSemNF(mesV) + Round(netS * (1# - rNF), 2)
    Next kId
    
    ' 7. Atualizar linhas dinâmicas na DRE e no Fluxo de Caixa (100% segmentado!)
    Dim colsMes As Variant
    colsMes = Array("D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O")
    
    Dim m As Long, colL As String
    Dim sCMV As String, sCSP As String, sTax As String
    
    For m = 1 To 12
        colL = colsMes(m - 1)
        wsDRE.Range(colL & "13").Value = Round(vProd(m), 2)
        wsDRE.Range(colL & "14").Value = Round(vServ(m), 2)
        wsDRE.Range(colL & "18").Value = Round(vDesc(m), 2)
        
        sCMV = Replace(CStr(Round(vCMV(m), 2)), ",", ".")
        sCSP = Replace(CStr(Round(vCSP(m), 2)), ",", ".")
        sTax = Replace(CStr(Round(vTaxa(m), 2)), ",", ".")
        
        wsDRE.Range(colL & "21").Formula = "=SUMIFS(DESPESAS!$H:$H,DESPESAS!$E:$E,""4.1 (-) Custo das Mercadorias Vendidas"",DESPESAS!$L:$L," & m & ",DESPESAS!$M:$M,$E$5,DESPESAS!$J:$J,""<>Cancelada"")"
        wsDRE.Range(colL & "22").Formula = "=SUMIFS(DESPESAS!$H:$H,DESPESAS!$E:$E,""4.2 (-) Custo dos Serviços Prestados"",DESPESAS!$L:$L," & m & ",DESPESAS!$M:$M,$E$5,DESPESAS!$J:$J,""<>Cancelada"")"
        wsDRE.Range(colL & "31").Formula = "=" & sTax & "+SUMIFS(DESPESAS!$H:$H,DESPESAS!$E:$E,""8.1 Despesas Financeiras"",DESPESAS!$L:$L," & m & ",DESPESAS!$M:$M,$E$5,DESPESAS!$J:$J,""<>Cancelada"")"
        
        ' Fluxo de Caixa segmentado: Com Nota Fiscal (Cartão/Boleto/NF-e) vs Sem Nota Fiscal (PIX/Dinheiro)
        wsFC.Range(colL & "12").Value = Round(vProdComNF(m), 2)
        wsFC.Range(colL & "13").Value = Round(vProdSemNF(m), 2)
        wsFC.Range(colL & "14").Value = Round(vServComNF(m), 2)
        wsFC.Range(colL & "15").Value = Round(vServSemNF(m), 2)
        wsFC.Range(colL & "27").Formula = "=" & sTax & "+SUMIFS(DESPESAS!$H:$H,DESPESAS!$F:$F,""Gastos com juros e taxas bancos"",DESPESAS!$N:$N," & m & ",DESPESAS!$O:$O,$E$5,DESPESAS!$J:$J,""Paga"")"
    Next m
    
    Call SincronizarNotasAEmitir
    Application.Calculate
    
FimAtualizacao:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    bAtualizandoFinanceiro = False
End Sub

Public Sub InicializarFormDespesas(ByVal frm As Object)
    On Error Resume Next
    With frm
        .CboCategoriaFluxo.Clear
        .CboCategoriaFluxo.AddItem "Aluguel da empresa"
        .CboCategoriaFluxo.AddItem "Energia elétrica da empresa"
        .CboCategoriaFluxo.AddItem "Água da empresa"
        .CboCategoriaFluxo.AddItem "Telefone da empresa"
        .CboCategoriaFluxo.AddItem "Internet da empresa"
        .CboCategoriaFluxo.AddItem "Folha de pagamento"
        .CboCategoriaFluxo.AddItem "Retirada do(s) proprietário(s)"
        .CboCategoriaFluxo.AddItem "DAS - Documento de Arrecadação Simples"
        .CboCategoriaFluxo.AddItem "Carnê de arrecadação - MEI"
        .CboCategoriaFluxo.AddItem "Outros tributos (impostos, taxas, etc.)"
        .CboCategoriaFluxo.AddItem "Gastos com produtos para venda"
        .CboCategoriaFluxo.AddItem "Gastos com serviços prestados"
        .CboCategoriaFluxo.AddItem "Gastos com juros e taxas bancos"
        .CboCategoriaFluxo.AddItem "Serviços contábeis"
        .CboCategoriaFluxo.AddItem "Manutenção da empresa"
        .CboCategoriaFluxo.AddItem "Manutenção do veículo da empresa"
        .CboCategoriaFluxo.AddItem "Combustível da empresa"
        .CboCategoriaFluxo.AddItem "Segurança da empresa"
        .CboCategoriaFluxo.AddItem "Despesas diversas da empresa"
        
        .CboGrupoDRE.Clear
        .CboGrupoDRE.AddItem "6.2 Despesas Administrativas"
        .CboGrupoDRE.AddItem "6.1 Despesas com Vendas"
        .CboGrupoDRE.AddItem "2.2 (-) Impostos e Contribuições sobre vendas"
        .CboGrupoDRE.AddItem "2.1 (-) Devoluções"
        .CboGrupoDRE.AddItem "4.1 (-) Custo das Mercadorias Vendidas"
        .CboGrupoDRE.AddItem "4.2 (-) Custo dos Serviços Prestados"
        .CboGrupoDRE.AddItem "8.1 Despesas Financeiras"
        .CboGrupoDRE.AddItem "11.1 Serviços de contabilidade"
        .CboGrupoDRE.AddItem "11.2 Manutenção de veículos"
        .CboGrupoDRE.AddItem "11.3 Manutenção da empresa"
        .CboGrupoDRE.AddItem "11.4 Seguro predial e instalação"
        .CboGrupoDRE.AddItem "11.5 Seguro produtos"
        .CboGrupoDRE.AddItem "11.6 Depreciação"
        .CboGrupoDRE.AddItem "13.1 Imposto de Renda"
        .CboGrupoDRE.AddItem "13.2 Contribuição Social sobre o Lucro Líquido"
        
        .CboFormaPagto.Clear
        .CboFormaPagto.AddItem "PIX"
        .CboFormaPagto.AddItem "Boleto"
        .CboFormaPagto.AddItem "Dinheiro"
        .CboFormaPagto.AddItem "Transferência"
        .CboFormaPagto.AddItem "Cartão de Débito"
        .CboFormaPagto.AddItem "Cartão de Crédito"
        .CboFormaPagto.AddItem "Débito Automático"
        
        .CboStatus.Clear
        .CboStatus.AddItem "Paga"
        .CboStatus.AddItem "Pendente"
        .CboStatus.AddItem "Cancelada"
        
        .CboFiltroMes.Clear
        .CboFiltroMes.AddItem "TODOS"
        .CboFiltroMes.AddItem "01 - Janeiro"
        .CboFiltroMes.AddItem "02 - Fevereiro"
        .CboFiltroMes.AddItem "03 - Março"
        .CboFiltroMes.AddItem "04 - Abril"
        .CboFiltroMes.AddItem "05 - Maio"
        .CboFiltroMes.AddItem "06 - Junho"
        .CboFiltroMes.AddItem "07 - Julho"
        .CboFiltroMes.AddItem "08 - Agosto"
        .CboFiltroMes.AddItem "09 - Setembro"
        .CboFiltroMes.AddItem "10 - Outubro"
        .CboFiltroMes.AddItem "11 - Novembro"
        .CboFiltroMes.AddItem "12 - Dezembro"
        .CboFiltroMes.Text = "TODOS"
        
        .CboFiltroAno.Clear
        .CboFiltroAno.AddItem "TODOS"
        .CboFiltroAno.AddItem "2025"
        .CboFiltroAno.AddItem "2026"
        .CboFiltroAno.AddItem "2027"
        .CboFiltroAno.Text = "2026"
        
        .CboFiltroStatus.Clear
        .CboFiltroStatus.AddItem "TODOS"
        .CboFiltroStatus.AddItem "Paga"
        .CboFiltroStatus.AddItem "Pendente"
        .CboFiltroStatus.AddItem "Cancelada"
        .CboFiltroStatus.Text = "TODOS"
        
        .LstDespesas.ColumnCount = 9
        .LstDespesas.ColumnWidths = "35 pt;62 pt;62 pt;62 pt;125 pt;135 pt;68 pt;62 pt;52 pt"
    End With
    
    Call LimparFormDespesas(frm)
    Call CarregarListaDespesas(frm)
    On Error GoTo 0
End Sub

Public Sub LimparFormDespesas(ByVal frm As Object)
    On Error Resume Next
    Dim wsD As Worksheet
    Set wsD = PlanDespesas()
    Dim proxId As Long
    proxId = 1
    If Not wsD Is Nothing Then
        Dim ult As Long, r As Long, idAt As Long
        ult = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
        For r = 2 To ult
            idAt = val(wsD.Cells(r, "A").Value)
            If idAt >= proxId Then proxId = idAt + 1
        Next r
    End If
    
    With frm
        .TxtID.Text = CStr(proxId)
        .TxtDataComp.Text = Format(Date, "dd/mm/yyyy")
        .TxtDataVenc.Text = Format(Date, "dd/mm/yyyy")
        .TxtDataPagto.Text = Format(Date, "dd/mm/yyyy")
        .CboStatus.Text = "Paga"
        .CboFormaPagto.Text = "PIX"
        .CboCategoriaFluxo.Text = "Aluguel da empresa"
        .CboGrupoDRE.Text = "6.2 Despesas Administrativas"
        .TxtDescricao.Text = ""
        .TxtValor.Text = "0,00"
        .LstDespesas.ListIndex = -1
    End With
    On Error GoTo 0
End Sub

Public Sub AoMudarCategoriaFluxo(ByVal frm As Object)
    On Error Resume Next
    Dim cat As String
    cat = Trim(frm.CboCategoriaFluxo.Text)
    If cat <> "" Then
        frm.CboGrupoDRE.Text = MapearGrupoDREPorCategoria(cat)
    End If
    On Error GoTo 0
End Sub

Public Sub AoMudarStatusDespesa(ByVal frm As Object)
    On Error Resume Next
    If UCase(Trim(frm.CboStatus.Text)) = "PAGA" Then
        If Trim(frm.TxtDataPagto.Text) = "" Then
            frm.TxtDataPagto.Text = Format(Date, "dd/mm/yyyy")
        End If
    ElseIf UCase(Trim(frm.CboStatus.Text)) = "PENDENTE" Then
        frm.TxtDataPagto.Text = ""
    End If
    On Error GoTo 0
End Sub

Public Sub CarregarListaDespesas(ByVal frm As Object)
    On Error GoTo TrataErroLista
    Dim wsD As Worksheet
    Set wsD = PlanDespesas()
    If wsD Is Nothing Then Exit Sub
    
    frm.LstDespesas.Clear
    
    Dim fMes As Long, fAno As Long, fStatus As String
    fMes = 0
    If Left(Trim(frm.CboFiltroMes.Text), 5) <> "TODOS" And Trim(frm.CboFiltroMes.Text) <> "" Then
        fMes = val(Left(Trim(frm.CboFiltroMes.Text), 2))
    End If
    
    fAno = 0
    If UCase(Trim(frm.CboFiltroAno.Text)) <> "TODOS" And Trim(frm.CboFiltroAno.Text) <> "" Then
        fAno = val(frm.CboFiltroAno.Text)
    End If
    
    fStatus = UCase(Trim(frm.CboFiltroStatus.Text))
    If fStatus = "" Then fStatus = "TODOS"
    
    Dim totMes As Double, totPagas As Double, totPend As Double
    totMes = 0#: totPagas = 0#: totPend = 0#
    
    Dim ult As Long, r As Long, idx As Long
    ult = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    idx = 0
    
    For r = 2 To ult
        If Trim(wsD.Cells(r, "A").Text) <> "" Then
            Dim mReg As Long, aReg As Long, stReg As String, vlrReg As Double
            If IsDate(wsD.Cells(r, "B").Value) Then
                mReg = Month(CDate(wsD.Cells(r, "B").Value))
                aReg = Year(CDate(wsD.Cells(r, "B").Value))
            Else
                mReg = val(wsD.Cells(r, "L").Value)
                aReg = val(wsD.Cells(r, "M").Value)
            End If
            stReg = Trim(wsD.Cells(r, "J").Text)
            vlrReg = ModFuncoes.ConverterParaDouble(wsD.Cells(r, "H").Value)
            
            Dim passaFiltro As Boolean
            passaFiltro = True
            If fMes > 0 And mReg <> fMes Then passaFiltro = False
            If fAno > 0 And aReg <> fAno Then passaFiltro = False
            If fStatus <> "TODOS" And UCase(stReg) <> fStatus Then passaFiltro = False
            
            If passaFiltro Then
                frm.LstDespesas.AddItem CStr(wsD.Cells(r, "A").Value)
                frm.LstDespesas.List(idx, 1) = Format(wsD.Cells(r, "B").Value, "dd/mm/yyyy")
                frm.LstDespesas.List(idx, 2) = Format(wsD.Cells(r, "C").Value, "dd/mm/yyyy")
                If IsDate(wsD.Cells(r, "D").Value) Then
                    frm.LstDespesas.List(idx, 3) = Format(wsD.Cells(r, "D").Value, "dd/mm/yyyy")
                Else
                    frm.LstDespesas.List(idx, 3) = "-"
                End If
                frm.LstDespesas.List(idx, 4) = Trim(wsD.Cells(r, "F").Text)
                frm.LstDespesas.List(idx, 5) = Trim(wsD.Cells(r, "G").Text)
                frm.LstDespesas.List(idx, 6) = Format(vlrReg, "#,##0.00")
                frm.LstDespesas.List(idx, 7) = Trim(wsD.Cells(r, "I").Text)
                frm.LstDespesas.List(idx, 8) = stReg
                idx = idx + 1
                
                If UCase(stReg) <> "CANCELADA" Then
                    totMes = totMes + vlrReg
                    If UCase(stReg) = "PAGA" Then
                        totPagas = totPagas + vlrReg
                    ElseIf UCase(stReg) = "PENDENTE" Then
                        totPend = totPend + vlrReg
                    End If
                End If
            End If
        End If
    Next r
    
    frm.LblResumoTotal.Caption = "TOTAL: R$ " & Format(totMes, "#,##0.00")
    frm.LblResumoPagas.Caption = "PAGAS: R$ " & Format(totPagas, "#,##0.00")
    frm.LblResumoPendentes.Caption = "PENDENTES: R$ " & Format(totPend, "#,##0.00")
    Exit Sub
    
TrataErroLista:
End Sub

Public Sub SelecionarItemListaDespesas(ByVal frm As Object)
    On Error Resume Next
    Dim idx As Long
    idx = frm.LstDespesas.ListIndex
    If idx < 0 Then Exit Sub
    
    Dim idSel As Long
    idSel = val(frm.LstDespesas.List(idx, 0))
    If idSel <= 0 Then Exit Sub
    
    Dim wsD As Worksheet
    Set wsD = PlanDespesas()
    Dim ult As Long, r As Long
    ult = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    
    For r = 2 To ult
        If val(wsD.Cells(r, "A").Value) = idSel Then
            frm.TxtID.Text = CStr(idSel)
            frm.TxtDataComp.Text = Format(wsD.Cells(r, "B").Value, "dd/mm/yyyy")
            frm.TxtDataVenc.Text = Format(wsD.Cells(r, "C").Value, "dd/mm/yyyy")
            If IsDate(wsD.Cells(r, "D").Value) Then
                frm.TxtDataPagto.Text = Format(wsD.Cells(r, "D").Value, "dd/mm/yyyy")
            Else
                frm.TxtDataPagto.Text = ""
            End If
            frm.CboGrupoDRE.Text = Trim(wsD.Cells(r, "E").Text)
            frm.CboCategoriaFluxo.Text = Trim(wsD.Cells(r, "F").Text)
            frm.TxtDescricao.Text = Trim(wsD.Cells(r, "G").Text)
            frm.TxtValor.Text = Format(ModFuncoes.ConverterParaDouble(wsD.Cells(r, "H").Value), "#,##0.00")
            frm.CboFormaPagto.Text = Trim(wsD.Cells(r, "I").Text)
            frm.CboStatus.Text = Trim(wsD.Cells(r, "J").Text)
            Exit For
        End If
    Next r
    On Error GoTo 0
End Sub

Public Sub SalvarDespesaForm(ByVal frm As Object)
    On Error GoTo TrataErroSalvar
    Dim vlr As Double
    vlr = ModFuncoes.ConverterParaDouble(frm.TxtValor.Text)
    If vlr <= 0 Then
        MsgBox "Informe um valor de despesa válido maior que zero!", vbExclamation, "Valor Inválido"
        frm.TxtValor.SetFocus
        Exit Sub
    End If
    
    If Trim(frm.CboCategoriaFluxo.Text) = "" Then
        MsgBox "Selecione a Categoria da Despesa (Fluxo de Caixa)!", vbExclamation, "Categoria Obrigatória"
        Exit Sub
    End If
    
    If Trim(frm.CboGrupoDRE.Text) = "" Then
        frm.CboGrupoDRE.Text = MapearGrupoDREPorCategoria(frm.CboCategoriaFluxo.Text)
    End If
    
    Dim dtComp As Date, dtVenc As Date
    If IsDate(frm.TxtDataComp.Text) Then dtComp = CDate(frm.TxtDataComp.Text) Else dtComp = Date
    If IsDate(frm.TxtDataVenc.Text) Then dtVenc = CDate(frm.TxtDataVenc.Text) Else dtVenc = dtComp
    
    Dim st As String
    st = Trim(frm.CboStatus.Text)
    If st = "" Then st = "Paga"
    
    Dim temPagto As Boolean, dtPagto As Date
    temPagto = False
    If UCase(st) = "PAGA" Then
        temPagto = True
        If IsDate(frm.TxtDataPagto.Text) Then dtPagto = CDate(frm.TxtDataPagto.Text) Else dtPagto = Date
    ElseIf IsDate(frm.TxtDataPagto.Text) And UCase(st) <> "PENDENTE" Then
        temPagto = True
        dtPagto = CDate(frm.TxtDataPagto.Text)
    End If
    
    Dim wsD As Worksheet
    Set wsD = PlanDespesas()
    Dim idDesp As Long
    idDesp = val(frm.TxtID.Text)
    If idDesp <= 0 Then idDesp = 1
    
    Dim ult As Long, r As Long, linGravar As Long
    ult = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    linGravar = 0
    For r = 2 To ult
        If val(wsD.Cells(r, "A").Value) = idDesp Then
            linGravar = r
            Exit For
        End If
    Next r
    If linGravar = 0 Then linGravar = ult + 1
    
    Dim opNome As String
    opNome = Trim(ModSeguranca.vNomeOperador)
    If opNome = "" Then opNome = "Administrador"
    
    wsD.Cells(linGravar, "A").Value = idDesp
    wsD.Cells(linGravar, "B").Value = dtComp
    wsD.Cells(linGravar, "C").Value = dtVenc
    If temPagto Then
        wsD.Cells(linGravar, "D").Value = dtPagto
        wsD.Cells(linGravar, "N").Value = Month(dtPagto)
        wsD.Cells(linGravar, "O").Value = Year(dtPagto)
    Else
        wsD.Cells(linGravar, "D").Value = ""
        wsD.Cells(linGravar, "N").Value = ""
        wsD.Cells(linGravar, "O").Value = ""
    End If
    wsD.Cells(linGravar, "E").Value = Trim(frm.CboGrupoDRE.Text)
    wsD.Cells(linGravar, "F").Value = Trim(frm.CboCategoriaFluxo.Text)
    wsD.Cells(linGravar, "G").Value = IIf(Trim(frm.TxtDescricao.Text) = "", Trim(frm.CboCategoriaFluxo.Text), Trim(frm.TxtDescricao.Text))
    wsD.Cells(linGravar, "H").Value = Round(vlr, 2)
    wsD.Cells(linGravar, "I").Value = IIf(Trim(frm.CboFormaPagto.Text) = "", "PIX", Trim(frm.CboFormaPagto.Text))
    wsD.Cells(linGravar, "J").Value = st
    wsD.Cells(linGravar, "K").Value = opNome
    wsD.Cells(linGravar, "L").Value = Month(dtComp)
    wsD.Cells(linGravar, "M").Value = Year(dtComp)
    
    Call AtualizarDemonstrativos
    Call CarregarListaDespesas(frm)
    Call LimparFormDespesas(frm)
    
    MsgBox "Despesa Nº " & idDesp & " salva e integrada à DRE e ao Fluxo de Caixa com sucesso!", vbInformation, "Despesa Registrada"
    Exit Sub
    
TrataErroSalvar:
    MsgBox "Erro ao salvar despesa: " & Err.Description, vbCritical, "Erro"
End Sub

Public Sub DarBaixaDespesaForm(ByVal frm As Object)
    On Error GoTo TrataErroBaixa
    Dim idx As Long
    idx = frm.LstDespesas.ListIndex
    If idx < 0 Then
        MsgBox "Selecione uma despesa na lista abaixo para dar baixa (marcar como Paga)!", vbExclamation, "Seleção Necessária"
        Exit Sub
    End If
    
    Dim idSel As Long
    idSel = val(frm.LstDespesas.List(idx, 0))
    Dim wsD As Worksheet
    Set wsD = PlanDespesas()
    Dim ult As Long, r As Long
    ult = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    
    For r = 2 To ult
        If val(wsD.Cells(r, "A").Value) = idSel Then
            wsD.Cells(r, "D").Value = Date
            wsD.Cells(r, "J").Value = "Paga"
            wsD.Cells(r, "N").Value = Month(Date)
            wsD.Cells(r, "O").Value = Year(Date)
            Exit For
        End If
    Next r
    
    Call AtualizarDemonstrativos
    Call CarregarListaDespesas(frm)
    Call LimparFormDespesas(frm)
    
    MsgBox "Baixa realizada com sucesso! A despesa Nº " & idSel & " foi marcada como PAGA e lançada no Fluxo de Caixa.", vbInformation, "Baixa Confirmada"
    Exit Sub
    
TrataErroBaixa:
    MsgBox "Erro ao dar baixa: " & Err.Description, vbCritical, "Erro"
End Sub

Public Sub ExcluirDespesaForm(ByVal frm As Object)
    On Error GoTo TrataErroExcluir
    Dim idx As Long
    idx = frm.LstDespesas.ListIndex
    If idx < 0 Then
        MsgBox "Selecione uma despesa na lista para excluir!", vbExclamation, "Seleção Necessária"
        Exit Sub
    End If
    
    Dim idSel As Long
    idSel = val(frm.LstDespesas.List(idx, 0))
    If MsgBox("Confirma a exclusão definitiva da Despesa Nº " & idSel & "?", vbQuestion + vbYesNo, "Confirmar Exclusão") = vbNo Then
        Exit Sub
    End If
    
    Dim wsD As Worksheet
    Set wsD = PlanDespesas()
    Dim ult As Long, r As Long
    ult = wsD.Cells(wsD.Rows.Count, "A").End(xlUp).Row
    
    For r = 2 To ult
        If val(wsD.Cells(r, "A").Value) = idSel Then
            wsD.Rows(r).Delete
            Exit For
        End If
    Next r
    
    Call AtualizarDemonstrativos
    Call CarregarListaDespesas(frm)
    Call LimparFormDespesas(frm)
    
    MsgBox "Despesa Nº " & idSel & " excluída e demonstrativos recalculados!", vbInformation, "Exclusão Concluída"
    Exit Sub
    
TrataErroExcluir:
    MsgBox "Erro ao excluir despesa: " & Err.Description, vbCritical, "Erro"
End Sub



