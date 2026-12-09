Attribute VB_Name = "ModFichas"
Option Explicit
Option Compare Text

Public gFichasInitVenda As Long
Public gFichasInitCliente As Long

Public Function PlanControleFichas() As Worksheet
    On Error Resume Next
    Set PlanControleFichas = ThisWorkbook.Sheets("CONTROLE_FICHAS")
    On Error GoTo 0
End Function

Public Function LerConfigValor(ByVal chave As String, ByVal padrao As String) As String
    Dim wsCfg As Worksheet
    On Error Resume Next
    Set wsCfg = ThisWorkbook.Sheets("CONFIG")
    On Error GoTo 0
    If wsCfg Is Nothing Then
        LerConfigValor = padrao
        Exit Function
    End If
    Dim ult As Long, r As Long
    ult = wsCfg.Cells(wsCfg.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ult
        If UCase(Trim(wsCfg.Cells(r, "A").Text)) = UCase(Trim(chave)) Then
            Dim v As String
            v = Trim(wsCfg.Cells(r, "B").Text)
            If v <> "" Then
                LerConfigValor = v
                Exit Function
            End If
        End If
    Next r
    LerConfigValor = padrao
End Function

Public Function ObterPastaDocumentos() As String
    Dim fso As Object, p As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    p = LerConfigValor("PASTA_DOCUMENTOS", ThisWorkbook.Path & "\Documentos_Vivaben")
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    If Not fso.FolderExists(p) Then
        If fso.FolderExists(ThisWorkbook.Path & "\Documentos_Vivaben") Then
            p = ThisWorkbook.Path & "\Documentos_Vivaben"
        End If
    End If
    ObterPastaDocumentos = p
End Function

Public Function ObterPastaManuais() As String
    Dim p As String
    p = LerConfigValor("PASTA_MANUAIS", "U:\Manuais_Vivaben")
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    ObterPastaManuais = p
End Function

Public Function ObterPastaFichasClientes() As String
    Dim fso As Object, pBase As String, pDest As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    pBase = ModRelatorios.ObterPastaLocalRelatorios()
    pDest = pBase & "\Fichas_Clientes"
    If Not fso.FolderExists(pDest) Then fso.CreateFolder pDest
    ObterPastaFichasClientes = pDest
End Function

Public Function ResolverCaminhoArquivoDoc(ByVal nomeArq As String) As String
    Dim fso As Object, pDocs As String, pMan As String, cand As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    nomeArq = Trim(nomeArq)
    If nomeArq = "" Then Exit Function
    pDocs = ObterPastaDocumentos()
    pMan = ObterPastaManuais()

    cand = pDocs & "\" & nomeArq
    If fso.FileExists(cand) Then
        ResolverCaminhoArquivoDoc = cand
        Exit Function
    End If
    cand = pMan & "\" & nomeArq
    If fso.FileExists(cand) Then
        ResolverCaminhoArquivoDoc = cand
        Exit Function
    End If
End Function

Public Function ListarCatalogoDocumentos() As Variant
    ' Retorna Collection de strings no formato "ARQUIVO|ORIGEM" (ordem padronizada + termos dinamicos da pasta)
    Dim col As New Collection, dictSeen As Object
    Set dictSeen = CreateObject("Scripting.Dictionary")

    Dim baseList As Variant, i As Long, nm As String, fullP As String
    baseList = Array( _
        "00_CHECKLIST_CAPA", _
        "FICHA DE ANAMNESE FACIAL.pdf", _
        "FICHA DE ANAMNESE CORPORAL.pdf", _
        "09_Ficha_Avaliacao_e_Indicacao_Dra_Rozi.docx", _
        "Termo de uso de imagem.pdf" _
    )
    For i = LBound(baseList) To UBound(baseList)
        nm = CStr(baseList(i))
        If nm = "00_CHECKLIST_CAPA" Then
            col.Add nm
            dictSeen(LCase$(nm)) = True
        Else
            fullP = ResolverCaminhoArquivoDoc(nm)
            If fullP <> "" And Not dictSeen.Exists(LCase$(nm)) Then
                col.Add nm
                dictSeen(LCase$(nm)) = True
            End If
        End If
    Next i

    ' Varrer dinamicamente todos os Termo* (.docx/.pdf) em U:\Documentos Vivaben
    Dim fso As Object, pDocs As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    pDocs = ObterPastaDocumentos()
    If fso.FolderExists(pDocs) Then
        Dim fld As Object, fl As Object, arrExtra() As String, cnt As Long
        Set fld = fso.GetFolder(pDocs)
        cnt = 0
        For Each fl In fld.Files
            Dim ext As String
            ext = LCase$(fso.GetExtensionName(fl.Name))
            If (ext = "docx" Or ext = "pdf") And Left$(fl.Name, 2) <> "~$" Then
                If Not dictSeen.Exists(LCase$(fl.Name)) And InStr(1, fl.Name, "Lista de documentos", vbTextCompare) = 0 Then
                    cnt = cnt + 1
                    ReDim Preserve arrExtra(1 To cnt)
                    arrExtra(cnt) = fl.Name
                    dictSeen(LCase$(fl.Name)) = True
                End If
            End If
        Next fl
        ' Ordenar alfabeticamente
        Dim a As Long, b As Long, tmp As String
        For a = 1 To cnt - 1
            For b = a + 1 To cnt
                If StrComp(arrExtra(b), arrExtra(a), vbTextCompare) < 0 Then
                    tmp = arrExtra(a): arrExtra(a) = arrExtra(b): arrExtra(b) = tmp
                End If
            Next b
        Next a
        For a = 1 To cnt
            col.Add arrExtra(a)
        Next a
    End If

    Set ListarCatalogoDocumentos = col
End Function

Public Sub MapearDocumentosDaVenda(ByVal idVenda As Long, _
                                    ByRef dictDocsSel As Object, _
                                    ByRef servicosTxt As String, _
                                    ByRef pendenciasTxt As String)
    Set dictDocsSel = CreateObject("Scripting.Dictionary")
    dictDocsSel("00_CHECKLIST_CAPA") = True
    dictDocsSel("Termo de uso de imagem.pdf") = True
    servicosTxt = ""
    pendenciasTxt = ""

    Dim wsIt As Worksheet, wsP As Worksheet
    Set wsIt = ThisWorkbook.Sheets("ITENS_VENDA")
    Set wsP = ThisWorkbook.Sheets("PRODUTOS_SERVICOS")

    Dim dictTipo As Object, dictMapDoc As Object, ultP As Long, r As Long
    Set dictTipo = CreateObject("Scripting.Dictionary")
    Set dictMapDoc = CreateObject("Scripting.Dictionary")
    ultP = wsP.Cells(wsP.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ultP
        Dim idP As Long
        idP = val(wsP.Cells(r, "A").Value)
        If idP > 0 Then
            dictTipo(idP) = Trim(wsP.Cells(r, "B").Text)
            dictMapDoc(idP) = Trim(wsP.Cells(r, "I").Text)
        End If
    Next r

    Dim ultI As Long, idPr As Long, descIt As String, tipoIt As String, docMap As String
    ultI = wsIt.Cells(wsIt.Rows.Count, "A").End(xlUp).Row
    For r = 2 To ultI
        If val(wsIt.Cells(r, "B").Value) = idVenda Then
            idPr = val(wsIt.Cells(r, "C").Value)
            descIt = Trim(wsIt.Cells(r, "D").Text)
            If dictTipo.Exists(idPr) Then tipoIt = dictTipo(idPr) Else tipoIt = ""
            If Left$(UCase$(tipoIt), 4) = "SERV" Or tipoIt = "" Then
                If servicosTxt <> "" Then servicosTxt = servicosTxt & "; "
                servicosTxt = servicosTxt & descIt

                docMap = ""
                If dictMapDoc.Exists(idPr) Then docMap = dictMapDoc(idPr)
                If docMap = "" Then
                    ' Fallback basico caso seja um servico recem-criado sem coluna I preenchida
                    dictDocsSel("FICHA DE ANAMNESE FACIAL.pdf") = True
                    If pendenciasTxt <> "" Then pendenciasTxt = pendenciasTxt & "; "
                    pendenciasTxt = pendenciasTxt & descIt
                Else
                    Dim parts() As String, k As Long, tok As String
                    parts = Split(docMap, "|")
                    For k = LBound(parts) To UBound(parts)
                        tok = Trim(parts(k))
                        If tok <> "" Then
                            If InStr(1, tok, "PENDENTE", vbTextCompare) > 0 Then
                                If pendenciasTxt <> "" Then pendenciasTxt = pendenciasTxt & "; "
                                pendenciasTxt = pendenciasTxt & descIt
                            ElseIf UCase$(tok) = "ANAMNESE_FACIAL" Then
                                dictDocsSel("FICHA DE ANAMNESE FACIAL.pdf") = True
                            ElseIf UCase$(tok) = "ANAMNESE_CORPORAL" Then
                                dictDocsSel("FICHA DE ANAMNESE CORPORAL.pdf") = True
                            Else
                                dictDocsSel(tok) = True
                            End If
                        End If
                    Next k
                End If
            End If
        End If
    Next r
End Sub

Public Sub AbrirFichasCliente()
    gFichasInitVenda = 0
    gFichasInitCliente = 0
    FormFichasCliente.Show
End Sub

Public Sub AbrirFichasParaVenda(ByVal idVenda As Long)
    gFichasInitVenda = idVenda
    gFichasInitCliente = 0
    FormFichasCliente.Show
End Sub

Public Sub AbrirFichasParaCliente(ByVal idCli As Long)
    gFichasInitVenda = 0
    gFichasInitCliente = idCli
    FormFichasCliente.Show
End Sub

Private Function LimparNomeSimples(ByVal s As String) As String
    LimparNomeSimples = ModRelatorios.LimparNomeArquivo(s)
End Function

Public Function GerarChecklistCapaPDF(ByVal pastaDestino As String, _
                                      ByVal idVenda As Long, _
                                      ByVal nomeCli As String, _
                                      ByVal cpfCli As String, _
                                      ByVal rgCli As String, _
                                      ByVal telCli As String, _
                                      ByVal dtNascCli As String, _
                                      ByVal endCli As String, _
                                      ByVal servicosTxt As String, _
                                      ByVal docsTxt As String, _
                                      ByVal pendenciasTxt As String) As String
    Dim wsTmp As Worksheet, wsOld As Worksheet
    On Error Resume Next
    Set wsOld = ThisWorkbook.Sheets("CHECKLIST_TEMP")
    If Not wsOld Is Nothing Then
        Application.DisplayAlerts = False
        wsOld.Delete
        Application.DisplayAlerts = True
    End If
    On Error GoTo ErrCapa

    Set wsTmp = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Sheets(1))
    wsTmp.Name = "CHECKLIST_TEMP"

    With wsTmp
        .Cells.Font.Name = "Segoe UI"
        .Cells.Font.Size = 9.5
        .Columns("A").ColumnWidth = 24
        .Columns("B").ColumnWidth = 39
        .Columns("C").ColumnWidth = 27

        ' Cabeçalho
        .Range("A1:C1").Merge
        .Range("A1").Value = "INSTITUTO VIVABEN — CAPA E CHECKLIST DE PRONTUÁRIO & TERMOS"
        .Range("A1:C1").Interior.Color = RGB(24, 50, 76)
        .Range("A1:C1").Font.Color = RGB(255, 255, 255)
        .Range("A1:C1").Font.Size = 12
        .Range("A1:C1").Font.Bold = True
        .Range("A1:C1").HorizontalAlignment = xlCenter
        .Range("A1:C1").VerticalAlignment = xlCenter
        .Rows(1).RowHeight = 30

        .Range("A2:C2").Merge
        .Range("A2").Value = "CNPJ: " & LerConfigValor("CNPJ", "69.029.862/0001-43") & "  |  " & _
                            LerConfigValor("ENDERECO", "QND 25, Lote 3, Taguatinga Norte") & " - " & _
                            LerConfigValor("CIDADE_UF", "Brasília/DF, CEP 72.120-250") & "  |  Tel: " & _
                            LerConfigValor("TELEFONE", "(61) 98124-0210")
        .Range("A2:C2").Interior.Color = RGB(110, 75, 58)
        .Range("A2:C2").Font.Color = RGB(255, 255, 255)
        .Range("A2:C2").Font.Size = 8.5
        .Range("A2:C2").HorizontalAlignment = xlCenter
        .Rows(2).RowHeight = 20

        .Rows(3).RowHeight = 8

        ' Bloco Paciente
        .Range("A4:C4").Merge
        .Range("A4").Value = "1. DADOS CADASTRAIS DO(A) PACIENTE"
        .Range("A4:C4").Interior.Color = RGB(212, 179, 150)
        .Range("A4:C4").Font.Bold = True
        .Range("A4:C4").Font.Color = RGB(24, 50, 76)
        .Rows(4).RowHeight = 20

        Dim dadosCli As Variant, r As Long, k As Long
        dadosCli = Array( _
            Array("Nome Completo:", nomeCli, IIf(idVenda > 0, "Venda Nº " & Format(idVenda, "0000"), "Pré-Atendimento / Avaliação")), _
            Array("CPF:", IIf(cpfCli <> "", cpfCli, "(NÃO INFORMADO — SOLICITAR NA RECEPÇÃO)"), "RG: " & IIf(rgCli <> "", rgCli, "______________")), _
            Array("Telefone / WhatsApp:", IIf(telCli <> "", telCli, "(__) _____-____"), "Nascimento: " & IIf(dtNascCli <> "", dtNascCli, "__/__/____")), _
            Array("Endereço:", IIf(endCli <> "", endCli, "____________________________________"), "Emitido em: " & Format(Now, "dd/mm/yyyy hh:nn")) _
        )
        r = 5
        For k = LBound(dadosCli) To UBound(dadosCli)
            .Cells(r, 1).Value = dadosCli(k)(0)
            .Cells(r, 1).Font.Bold = True
            .Cells(r, 1).Interior.Color = RGB(247, 244, 239)
            .Cells(r, 2).NumberFormat = "@"
            .Cells(r, 2).Value = CStr(dadosCli(k)(1))
            .Cells(r, 2).HorizontalAlignment = xlLeft
            .Cells(r, 3).Value = dadosCli(k)(2)
            .Cells(r, 3).HorizontalAlignment = xlLeft
            With .Range(.Cells(r, 1), .Cells(r, 3))
                .Borders.LineStyle = xlContinuous
                .Borders.Color = RGB(212, 179, 150)
                .VerticalAlignment = xlCenter
            End With
            .Rows(r).RowHeight = 20
            r = r + 1
        Next k

        r = r + 1
        .Range(.Cells(r, 1), .Cells(r, 3)).Merge
        .Cells(r, 1).Value = "2. PROCEDIMENTOS / CONTEXTO DO ATENDIMENTO"
        .Range(.Cells(r, 1), .Cells(r, 3)).Interior.Color = RGB(212, 179, 150)
        .Cells(r, 1).Font.Bold = True
        .Cells(r, 1).Font.Color = RGB(24, 50, 76)
        .Rows(r).RowHeight = 20
        r = r + 1

        .Range(.Cells(r, 1), .Cells(r, 3)).Merge
        .Cells(r, 1).Value = IIf(servicosTxt <> "", servicosTxt, "Avaliação Diagnóstica (2h) / Atendimento Geral — Preencher ficha de indicação da Dra. Rozi.")
        .Cells(r, 1).WrapText = True
        .Range(.Cells(r, 1), .Cells(r, 3)).Borders.LineStyle = xlContinuous
        .Range(.Cells(r, 1), .Cells(r, 3)).Borders.Color = RGB(212, 179, 150)
        .Rows(r).RowHeight = 34
        r = r + 2

        ' Lista de Documentos do Kit
        .Range(.Cells(r, 1), .Cells(r, 3)).Merge
        .Cells(r, 1).Value = "3. DOCUMENTOS & TERMOS INTEGRANTES DESTE PRONTUÁRIO (CONFERÊNCIA)"
        .Range(.Cells(r, 1), .Cells(r, 3)).Interior.Color = RGB(212, 179, 150)
        .Cells(r, 1).Font.Bold = True
        .Cells(r, 1).Font.Color = RGB(24, 50, 76)
        .Rows(r).RowHeight = 20
        r = r + 1

        Dim docArr() As String, dIdx As Long
        docArr = Split(docsTxt, "|")
        For dIdx = LBound(docArr) To UBound(docArr)
            Dim dNom As String
            dNom = Trim(docArr(dIdx))
            If dNom <> "" And dNom <> "00_CHECKLIST_CAPA" Then
                .Cells(r, 1).Value = "[   ] Entregue   [   ] Assinado"
                .Cells(r, 1).Font.Bold = True
                .Range(.Cells(r, 2), .Cells(r, 3)).Merge
                .Cells(r, 2).Value = dNom
                With .Range(.Cells(r, 1), .Cells(r, 3))
                    .Borders.LineStyle = xlContinuous
                    .Borders.Color = RGB(212, 179, 150)
                    .VerticalAlignment = xlCenter
                End With
                .Rows(r).RowHeight = 20
                r = r + 1
            End If
        Next dIdx

        If pendenciasTxt <> "" Then
            r = r + 1
            .Range(.Cells(r, 1), .Cells(r, 3)).Merge
            .Cells(r, 1).Value = "ATENÇÃO CLÍNICA — PROCEDIMENTOS SEM TCLE ESPECÍFICO APROVADO NA PASTA: " & pendenciasTxt & _
                                " (Validar conduta e termo provisório com a Dra. Rozi antes da sessão.)"
            .Cells(r, 1).WrapText = True
            .Cells(r, 1).Font.Bold = True
            .Cells(r, 1).Font.Color = RGB(146, 64, 14)
            .Range(.Cells(r, 1), .Cells(r, 3)).Interior.Color = RGB(254, 243, 199)
            .Range(.Cells(r, 1), .Cells(r, 3)).Borders.LineStyle = xlContinuous
            .Rows(r).RowHeight = 36
            r = r + 1
        End If

        r = r + 1
        .Range(.Cells(r, 1), .Cells(r, 3)).Merge
        .Cells(r, 1).Value = "REGRA DE OURO VIVABEN: Nenhuma sessão pode ser iniciada sem Ficha Cadastral (CPF), Anamnese e TCLE assinados."
        .Cells(r, 1).Font.Bold = True
        .Cells(r, 1).Font.Size = 8.5
        .Cells(r, 1).Font.Color = RGB(24, 50, 76)
        .Rows(r).RowHeight = 18
        r = r + 2

        .Range(.Cells(r, 1), .Cells(r, 2)).Merge
        .Cells(r, 1).Value = "Recepção / Conferência: _________________________________"
        .Cells(r, 3).Value = "Profissional: ______________________"
        .Rows(r).RowHeight = 22

        With .PageSetup
            .Orientation = xlPortrait
            .PaperSize = xlPaperA4
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = 1
            .LeftMargin = Application.InchesToPoints(0.4)
            .RightMargin = Application.InchesToPoints(0.4)
            .TopMargin = Application.InchesToPoints(0.4)
            .BottomMargin = Application.InchesToPoints(0.4)
        End With

        Dim outPdf As String
        outPdf = pastaDestino & "\00_Checklist_Prontuario_" & LimparNomeSimples(nomeCli) & ".pdf"
        .ExportAsFixedFormat Type:=xlTypePDF, Filename:=outPdf, Quality:=xlQualityStandard, OpenAfterPublish:=False
        GerarChecklistCapaPDF = outPdf
    End With

ErrCapa:
    On Error Resume Next
    If Not wsTmp Is Nothing Then
        Application.DisplayAlerts = False
        wsTmp.Delete
        Application.DisplayAlerts = True
    End If
    On Error GoTo 0
End Function

Public Function GerarKitDocumentos(ByVal idVenda As Long, _
                                     ByVal idCli As Long, _
                                     ByVal colDocs As Collection, _
                                     ByVal servicosTxt As String, _
                                     ByVal pendenciasTxt As String, _
                                     Optional ByVal modoSilencioso As Boolean = False) As String
    Dim wsCli As Worksheet, rCli As Long, r As Long, ultC As Long
    Set wsCli = ThisWorkbook.Sheets("CLIENTES")
    ultC = wsCli.Cells(wsCli.Rows.Count, "A").End(xlUp).Row
    rCli = 0
    For r = 2 To ultC
        If val(wsCli.Cells(r, "A").Value) = idCli Then
            rCli = r
            Exit For
        End If
    Next r

    Dim nomeCli As String, cpfCli As String, telCli As String, rgCli As String, dtNascCli As String, endCli As String
    If rCli > 0 Then
        nomeCli = Trim(wsCli.Cells(rCli, "B").Text)
        cpfCli = Trim(wsCli.Cells(rCli, "C").Text)
        telCli = Trim(wsCli.Cells(rCli, "D").Text)
        endCli = Trim(wsCli.Cells(rCli, "F").Text)
        If Trim(wsCli.Cells(rCli, "G").Text) <> "" Then
            If endCli <> "" Then endCli = endCli & ", " & Trim(wsCli.Cells(rCli, "G").Text) Else endCli = Trim(wsCli.Cells(rCli, "G").Text)
        End If
        dtNascCli = Trim(wsCli.Cells(rCli, "H").Text)
        rgCli = Trim(wsCli.Cells(rCli, "J").Text)
    End If
    If nomeCli = "" Then nomeCli = "Cliente_ID_" & CStr(idCli)

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim pastaRoot As String, pastaCli As String, pastaKit As String
    pastaRoot = ObterPastaFichasClientes()
    pastaCli = pastaRoot & "\" & LimparNomeSimples(nomeCli) & "_ID" & Format(idCli, "000")
    If Not fso.FolderExists(pastaCli) Then fso.CreateFolder pastaCli
    If idVenda > 0 Then
        pastaKit = pastaCli & "\Venda_" & Format(idVenda, "0000")
    Else
        pastaKit = pastaCli & "\Avaliacao_" & Format(Date, "yyyy-mm-dd")
    End If
    If Not fso.FolderExists(pastaKit) Then fso.CreateFolder pastaKit

    ' Montar texto dos documentos selecionados
    Dim docsListTxt As String, idx As Long, nmDoc As String, incluiCapa As Boolean
    docsListTxt = "": incluiCapa = False
    For idx = 1 To colDocs.Count
        nmDoc = Trim(CStr(colDocs(idx)))
        If nmDoc = "00_CHECKLIST_CAPA" Then
            incluiCapa = True
        ElseIf nmDoc <> "" Then
            If docsListTxt <> "" Then docsListTxt = docsListTxt & " | "
            docsListTxt = docsListTxt & nmDoc
        End If
    Next idx

    Dim geradosCnt As Long
    geradosCnt = 0
    If incluiCapa Then
        Dim pCapa As String
        pCapa = GerarChecklistCapaPDF(pastaKit, idVenda, nomeCli, cpfCli, rgCli, telCli, dtNascCli, endCli, servicosTxt, docsListTxt, pendenciasTxt)
        If pCapa <> "" Then geradosCnt = geradosCnt + 1
    End If

    ' Abrir Word COM apenas se houver algum .docx na selecao
    Dim temDocx As Boolean
    temDocx = False
    For idx = 1 To colDocs.Count
        If LCase$(Right$(CStr(colDocs(idx)), 5)) = ".docx" Then
            temDocx = True
            Exit For
        End If
    Next idx

    Dim wdApp As Object
    Set wdApp = Nothing
    If temDocx Then
        On Error Resume Next
        Set wdApp = CreateObject("Word.Application")
        If Not wdApp Is Nothing Then
            wdApp.Visible = False
            wdApp.DisplayAlerts = 0
        End If
        On Error GoTo 0
    End If

    Dim seqNum As Long
    seqNum = 1
    For idx = 1 To colDocs.Count
        nmDoc = Trim(CStr(colDocs(idx)))
        If nmDoc <> "" And nmDoc <> "00_CHECKLIST_CAPA" Then
            Dim srcPath As String, ext As String, baseNoExt As String, destPath As String
            srcPath = ResolverCaminhoArquivoDoc(nmDoc)
            If srcPath <> "" Then
                ext = LCase$(fso.GetExtensionName(nmDoc))
                baseNoExt = Left$(nmDoc, Len(nmDoc) - Len(ext) - 1)
                If ext = "pdf" Then
                    destPath = pastaKit & "\" & Format(seqNum, "00") & "_" & LimparNomeSimples(baseNoExt) & ".pdf"
                    fso.CopyFile srcPath, destPath, True
                    geradosCnt = geradosCnt + 1
                    seqNum = seqNum + 1
                ElseIf ext = "docx" Then
                    Dim tmpDocx As String
                    tmpDocx = Environ$("TEMP") & "\vivaben_tmp_" & Format(seqNum, "00") & "_" & LimparNomeSimples(baseNoExt) & ".docx"
                    fso.CopyFile srcPath, tmpDocx, True
                    destPath = pastaKit & "\" & Format(seqNum, "00") & "_" & LimparNomeSimples(baseNoExt) & ".pdf"
                    If Not wdApp Is Nothing Then
                        On Error GoTo FalhaWordDoc
                        Dim wdDoc As Object
                        Set wdDoc = wdApp.Documents.Open(Filename:=tmpDocx, ReadOnly:=False, AddToRecentFiles:=False)
                        ' Carimbo discreto de Prontuario no cabecalho da pagina (nao altera texto clinico)
                        Dim carimbo As String
                        carimbo = "PRONTUÁRIO VIVABEN  |  Paciente: " & nomeCli & _
                                  "  |  CPF: " & IIf(cpfCli <> "", cpfCli, "___.___.___-__") & _
                                  "  |  Tel: " & IIf(telCli <> "", telCli, "-") & _
                                  IIf(idVenda > 0, "  |  Venda #" & Format(idVenda, "0000"), "  |  Avaliação") & _
                                  "  |  " & Format(Date, "dd/mm/yyyy")
                        Dim hdrRng As Object
                        Set hdrRng = wdDoc.Sections(1).Headers(1).Range
                        If InStr(1, hdrRng.Text, "PRONTUÁRIO VIVABEN", vbTextCompare) = 0 Then
                            hdrRng.Collapse Direction:=1 ' wdCollapseStart
                            hdrRng.InsertBefore carimbo & vbCr
                            hdrRng.Font.Name = "Segoe UI"
                            hdrRng.Font.Size = 8
                            hdrRng.Font.Color = RGB(24, 50, 76)
                        End If
                        wdDoc.ExportAsFixedFormat OutputFileName:=destPath, ExportFormat:=17, OpenAfterExport:=False ' 17 = wdExportFormatPDF
                        wdDoc.Close SaveChanges:=False
                        Set wdDoc = Nothing
                        On Error Resume Next
                        fso.DeleteFile tmpDocx, True
                        On Error GoTo 0
                        geradosCnt = geradosCnt + 1
                        seqNum = seqNum + 1
                        GoTo ProxDoc
FalhaWordDoc:
                        On Error Resume Next
                        If Not wdDoc Is Nothing Then wdDoc.Close SaveChanges:=False
                        Set wdDoc = Nothing
                        fso.CopyFile srcPath, pastaKit & "\" & Format(seqNum, "00") & "_" & nmDoc, True
                        fso.DeleteFile tmpDocx, True
                        On Error GoTo 0
                        geradosCnt = geradosCnt + 1
                        seqNum = seqNum + 1
                    Else
                        fso.CopyFile srcPath, pastaKit & "\" & Format(seqNum, "00") & "_" & nmDoc, True
                        fso.DeleteFile tmpDocx, True
                        geradosCnt = geradosCnt + 1
                        seqNum = seqNum + 1
                    End If
                End If
            End If
        End If
ProxDoc:
    Next idx

    If Not wdApp Is Nothing Then
        On Error Resume Next
        wdApp.Quit SaveChanges:=False
        Set wdApp = Nothing
        On Error GoTo 0
    End If

    ' Registrar no CONTROLE_FICHAS
    Call RegistrarLogControleFichas(idVenda, idCli, nomeCli, cpfCli, servicosTxt, docsListTxt, pastaKit)

    If Not modoSilencioso Then
        On Error Resume Next
        Shell "explorer.exe """ & pastaKit & """", vbNormalFocus
        On Error GoTo 0
    End If

    GerarKitDocumentos = pastaKit
End Function

Public Sub RegistrarLogControleFichas(ByVal idVenda As Long, _
                                      ByVal idCli As Long, _
                                      ByVal nomeCli As String, _
                                      ByVal cpfCli As String, _
                                      ByVal servicosTxt As String, _
                                      ByVal docsTxt As String, _
                                      ByVal pastaKit As String)
    Dim wsC As Worksheet
    Set wsC = PlanControleFichas()
    If wsC Is Nothing Then Exit Sub

    Dim ult As Long, proxId As Long, r As Long, maxId As Long
    ult = wsC.Cells(wsC.Rows.Count, "A").End(xlUp).Row
    If ult < 6 Then ult = 6
    maxId = 0
    For r = 7 To ult
        If val(wsC.Cells(r, "A").Value) > maxId Then maxId = val(wsC.Cells(r, "A").Value)
    Next r
    proxId = maxId + 1
    Dim lin As Long
    lin = IIf(ult = 6 And Trim(wsC.Cells(7, "A").Text) = "", 7, ult + 1)

    Dim prevEv As Boolean
    prevEv = Application.EnableEvents
    Application.EnableEvents = False
    wsC.Cells(lin, 1).Value = proxId
    wsC.Cells(lin, 2).Value = Now
    wsC.Cells(lin, 2).NumberFormat = "dd/mm/yyyy hh:mm"
    wsC.Cells(lin, 3).Value = IIf(idVenda > 0, Format(idVenda, "0000"), "AVULSO")
    wsC.Cells(lin, 4).Value = idCli
    wsC.Cells(lin, 5).Value = nomeCli
    wsC.Cells(lin, 6).NumberFormat = "@"
    wsC.Cells(lin, 6).Value = IIf(cpfCli <> "", cpfCli, "(SEM CPF)")
    wsC.Cells(lin, 7).Value = IIf(servicosTxt <> "", servicosTxt, "Avaliação / Avulso")
    wsC.Cells(lin, 8).Value = docsTxt
    wsC.Cells(lin, 9).Value = "Pendente Assinatura"
    wsC.Cells(lin, 10).Value = ModSeguranca.vNomeOperador & " | " & pastaKit
    Application.EnableEvents = prevEv
End Sub

Public Function MarcarUltimoKitAssinado(ByVal idCli As Long, Optional ByVal idVenda As Long = 0) As Boolean
    Dim wsC As Worksheet
    Set wsC = PlanControleFichas()
    If wsC Is Nothing Then Exit Function
    Dim ult As Long, r As Long, alvo As Long
    ult = wsC.Cells(wsC.Rows.Count, "A").End(xlUp).Row
    alvo = 0
    For r = ult To 7 Step -1
        If val(wsC.Cells(r, "D").Value) = idCli Then
            If idVenda = 0 Or val(wsC.Cells(r, "C").Value) = idVenda Then
                alvo = r
                Exit For
            End If
        End If
    Next r
    If alvo > 0 Then
        wsC.Cells(alvo, 9).Value = "Assinado / Arquivado"
        wsC.Cells(alvo, 10).Value = wsC.Cells(alvo, 10).Text & " | Assin. OK em " & Format(Date, "dd/mm/yyyy") & " (" & ModSeguranca.vNomeOperador & ")"
        MarcarUltimoKitAssinado = True
    End If
End Function



