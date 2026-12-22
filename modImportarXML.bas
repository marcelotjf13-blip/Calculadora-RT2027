Attribute VB_Name = "modImportarXML"
Option Explicit

Private Const SENHA_PLANILHA As String = "RT@)@&"

Public Sub ImportarXML_NFe()
    Dim caminho As Variant

    #If Mac Then
        caminho = Application.GetOpenFilename
        If VarType(caminho) = vbBoolean Then Exit Sub
        If CStr(caminho) = "" Or CStr(caminho) = "False" Then Exit Sub
    #Else
        Dim fd As FileDialog
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        With fd
            .Title = "Selecione o arquivo XML da NF-e"
            .AllowMultiSelect = False
            .Filters.Clear
            .Filters.Add "Arquivos XML NF-e (*.xml)", "*.xml"
            .Filters.Add "Todos os arquivos (*.*)", "*.*"
            If .Show <> -1 Then Exit Sub
            caminho = .SelectedItems(1)
        End With
    #End If

    ImportarXML_Arquivo CStr(caminho), 0, False
End Sub

Public Sub ImportarXML_Arquivo(ByVal caminhoXML As String, Optional ByVal itemIndex As Long = 0, Optional ByVal silencioso As Boolean = False)
    Dim xmlTexto As String
    Dim infNFe As String, blocoIde As String, blocoEmit As String, blocoDest As String
    Dim blocoEnderEmit As String, blocoEnderDest As String
    Dim dets As Collection
    Dim detXml As String, blocoProd As String, blocoICMS As String, blocoII As String
    Dim ws As Worksheet

    Dim nNF As String, finNFe As String, indFinal As String, ufOrig As String, crt As String
    Dim xEmit As String, ufDest As String, indIEDest As String
    Dim cProd As String, xProd As String, ncm As String, cfop As String
    Dim orig As String, cst As String, modBCST As String, operacao As String, itemDesc As String
    Dim qCom As Double, vUnCom As Double, vProdXml As Double, vFrete As Double, vSeg As Double
    Dim vOutro As Double, vDesc As Double, pRedBC As Double
    Dim vBCII As Double, vII As Double, pII As Double, vDespAdu As Double, vICMSST As Double
    Dim chosenIdx As Long, i As Long
    Dim lista As String, resp As String, pTmp As String

    On Error GoTo ErrHandler

    xmlTexto = LerArquivoTexto(caminhoXML)
    If Len(xmlTexto) = 0 Then
        If Not silencioso Then MsgBox "Não foi possível ler o arquivo XML selecionado.", vbExclamation, "Importar XML NF-e"
        Exit Sub
    End If

    infNFe = ExtrairBloco(xmlTexto, "infNFe")
    If infNFe = "" Then
        If Not silencioso Then MsgBox "Arquivo XML não parece ser uma NF-e válida (tag infNFe não encontrada).", vbExclamation, "Importar XML NF-e"
        Exit Sub
    End If

    blocoIde = ExtrairBloco(infNFe, "ide")
    blocoEmit = ExtrairBloco(infNFe, "emit")
    blocoDest = ExtrairBloco(infNFe, "dest")
    blocoEnderEmit = ExtrairBloco(blocoEmit, "enderEmit")
    blocoEnderDest = ExtrairBloco(blocoDest, "enderDest")

    nNF = ExtrairTag(blocoIde, "nNF")
    finNFe = ExtrairTag(blocoIde, "finNFe")
    indFinal = ExtrairTag(blocoIde, "indFinal")
    ufOrig = ExtrairTag(blocoEnderEmit, "UF")
    crt = ExtrairTag(blocoEmit, "CRT")
    xEmit = ExtrairTag(blocoEmit, "xNome")
    ufDest = ExtrairTag(blocoEnderDest, "UF")
    indIEDest = ExtrairTag(blocoDest, "indIEDest")

    Set dets = ExtrairItensDet(infNFe)
    If dets.Count = 0 Then
        If Not silencioso Then MsgBox "Nenhum item (<det>) encontrado no XML.", vbExclamation, "Importar XML NF-e"
        Exit Sub
    End If

    If itemIndex >= 1 And itemIndex <= dets.Count Then
        chosenIdx = itemIndex
    ElseIf dets.Count = 1 Then
        chosenIdx = 1
    Else
        lista = "A NF-e " & nNF & " possui " & dets.Count & " itens. Digite o número do item para simular:" & vbCrLf & vbCrLf
        For i = 1 To dets.Count
            If i <= 15 Then
                pTmp = ExtrairBloco(CStr(dets(i)), "prod")
                lista = lista & i & " - [" & ExtrairTag(pTmp, "cProd") & "] " & _
                        Left(ExtrairTag(pTmp, "xProd"), 45) & _
                        " (R$ " & ExtrairTag(pTmp, "vProd") & ")" & vbCrLf
            End If
        Next i
        If dets.Count > 15 Then lista = lista & "... (total de " & dets.Count & " itens)"
        resp = InputBox(lista, "Escolher Item da NF-e " & nNF, "1")
        If Trim(resp) = "" Then Exit Sub
        If Not IsNumeric(resp) Then Exit Sub
        chosenIdx = CLng(resp)
        If chosenIdx < 1 Or chosenIdx > dets.Count Then
            MsgBox "Número de item inválido.", vbExclamation, "Importar XML NF-e"
            Exit Sub
        End If
    End If

    detXml = CStr(dets(chosenIdx))
    blocoProd = ExtrairBloco(detXml, "prod")
    blocoICMS = ExtrairBloco(detXml, "ICMS")
    blocoII = ExtrairBloco(detXml, "II")

    cProd = ExtrairTag(blocoProd, "cProd")
    xProd = ExtrairTag(blocoProd, "xProd")
    ncm = ApenasDigitos(ExtrairTag(blocoProd, "NCM"))
    cfop = ExtrairTag(blocoProd, "CFOP")
    qCom = ToDoubleXML(ExtrairTag(blocoProd, "qCom"))
    vUnCom = ToDoubleXML(ExtrairTag(blocoProd, "vUnCom"))
    vProdXml = ToDoubleXML(ExtrairTag(blocoProd, "vProd"))
    vFrete = ToDoubleXML(ExtrairTag(blocoProd, "vFrete"))
    vSeg = ToDoubleXML(ExtrairTag(blocoProd, "vSeg"))
    vOutro = ToDoubleXML(ExtrairTag(blocoProd, "vOutro"))
    vDesc = ToDoubleXML(ExtrairTag(blocoProd, "vDesc"))

    orig = ExtrairTag(blocoICMS, "orig")
    cst = ExtrairTag(blocoICMS, "CST")
    pRedBC = ToDoubleXML(ExtrairTag(blocoICMS, "pRedBC"))
    If pRedBC = 0 Then pRedBC = ToDoubleXML(ExtrairTag(blocoICMS, "pDif"))
    modBCST = ExtrairTag(blocoICMS, "modBCST")
    vICMSST = ToDoubleXML(ExtrairTag(blocoICMS, "vICMSST"))

    vBCII = ToDoubleXML(ExtrairTag(blocoII, "vBC"))
    vII = ToDoubleXML(ExtrairTag(blocoII, "vII"))
    vDespAdu = ToDoubleXML(ExtrairTag(blocoII, "vDespAdu"))
    If vBCII > 0 And vII > 0 Then pII = vII / vBCII Else pII = 0

    ' Em NF-e de Importação (CFOP 3xxx), dest/UF vem como EX; usa a UF do importador
    If UCase(Trim(ufDest)) = "EX" And ufOrig <> "" And UCase(Trim(ufOrig)) <> "EX" Then ufDest = ufOrig
    If UCase(Trim(ufOrig)) = "EX" And ufDest <> "" And UCase(Trim(ufDest)) <> "EX" Then ufOrig = ufDest

    ' Se vOutro (ex.: Siscomex) ficou fora da BC do II, joga em Desp. Aduaneiras (D27)
    If Left(Trim(cfop), 1) = "3" And vDespAdu = 0 And vOutro > 0 And vBCII > 0 Then
        If Abs((vProdXml + vFrete + vSeg) - vBCII) < 0.1 Then
            vDespAdu = vOutro
            vOutro = 0#
        End If
    End If

    operacao = MapOperacao(cfop, crt, indIEDest, finNFe, indFinal, modBCST, vICMSST)
    If cProd <> "" Then itemDesc = cProd & " - " & xProd Else itemDesc = xProd

    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets("Simulador RT 2027")
    ws.Unprotect SENHA_PLANILHA

    ws.Range("B23").Value = ncm
    ws.Range("B25").Value = itemDesc
    ws.Range("E25").Value = qCom
    ws.Range("F25").Value = vUnCom
    ws.Range("D27").Value = vDespAdu
    ws.Range("E27").Value = vFrete
    ws.Range("F27").Value = vSeg
    ws.Range("H27").Value = vOutro
    ws.Range("E28").Value = vDesc

    ws.Range("C32").Value = operacao
    If ufOrig <> "" Then ws.Range("C33").Value = ufOrig
    If ufDest <> "" Then ws.Range("C34").Value = ufDest
    ws.Range("C35").Value = MapOrigem(orig)
    ws.Range("C36").Value = MapCST(cst)

    ws.Range("C38").Value = "Automático (UF)"
    ws.Range("C39").Value = "Automático (Operação)"
    ws.Range("C40").Value = "Automático (RT 2027)"
    ws.Range("C41").Value = "Automático (RIPI)"
    ws.Range("C42").Value = "Automático (UF / Operação)"
    ws.Range("C43").Value = pRedBC / 100#
    ws.Range("C44").Value = 0#
    ws.Range("C45").Value = 0#
    ws.Range("C46").Value = 0#
    ws.Range("H15").Value = pII

    ws.EnableSelection = xlNoRestrictions
    ws.Protect SENHA_PLANILHA
    Application.CalculateFull
    Application.ScreenUpdating = True

    If Not silencioso Then
        MsgBox "XML importado com sucesso!" & vbCrLf & vbCrLf & _
               "NF-e: " & nNF & " (" & xEmit & ")" & vbCrLf & _
               "Item: " & itemDesc & vbCrLf & _
               "NCM: " & ncm & " | CFOP: " & cfop & " (" & ufOrig & " -> " & ufDest & ")" & vbCrLf & _
               "Operação: " & operacao & vbCrLf & _
               "ICMS-ST: R$ " & ws.Range("I16").Text & " | DIFAL: R$ " & ws.Range("I17").Text & vbCrLf & _
               "Total Projetado 2027: R$ " & ws.Range("H29").Text, vbInformation, "Calculadora RT 2027"
    End If
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not ws Is Nothing Then
        ws.EnableSelection = xlNoRestrictions
        ws.Protect SENHA_PLANILHA
    End If
    Application.ScreenUpdating = True
    If Not silencioso Then
        MsgBox "Erro ao importar XML: " & Err.Description, vbCritical, "Importar XML NF-e"
    End If
End Sub

Public Sub LimparDados_Simulador()
    Dim ws As Worksheet
    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets("Simulador RT 2027")
    ws.Unprotect SENHA_PLANILHA

    ' Alíquotas editáveis (padrão RT 2027)
    ws.Range("H8").Value = 0#
    ws.Range("H9").Value = 0#
    ws.Range("H11").Value = 0.104
    ws.Range("H12").Value = 0.0005
    ws.Range("H13").Value = 0.0005
    ws.Range("H14").Value = 0#
    ws.Range("H15").Value = 0#

    ' Dados do item, NCM e despesas
    ws.Range("B23").Value = ""
    ws.Range("B25").Value = ""
    ws.Range("E25").Value = 1#
    ws.Range("F25").Value = 0#
    ws.Range("D27").Value = 0#
    ws.Range("E27").Value = 0#
    ws.Range("F27").Value = 0#
    ws.Range("H27").Value = 0#
    ws.Range("E28").Value = 0#

    ' Parâmetros da operação fiscal (padrão automático)
    ws.Range("C32").Value = "Venda de Produção p/ Indústria / Revenda"
    ws.Range("C33").Value = "SP"
    ws.Range("C34").Value = "SP"
    ws.Range("C35").Value = "0 - Nacional (exceto 3, 4, 5 e 8)"
    ws.Range("C36").Value = "Automático (Operação)"
    ws.Range("C38").Value = "Automático (UF)"
    ws.Range("C39").Value = "Automático (Operação)"
    ws.Range("C40").Value = "Automático (RT 2027)"
    ws.Range("C41").Value = "Automático (RIPI)"
    ws.Range("C42").Value = "Automático (UF / Operação)"
    ws.Range("C43").Value = 0#
    ws.Range("C44").Value = 0#
    ws.Range("C45").Value = 0#
    ws.Range("C46").Value = 0#

    ws.EnableSelection = xlNoRestrictions
    ws.Protect SENHA_PLANILHA
    Application.CalculateFull
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not ws Is Nothing Then
        ws.EnableSelection = xlNoRestrictions
        ws.Protect SENHA_PLANILHA
    End If
    Application.ScreenUpdating = True
    MsgBox "Erro ao limpar os dados: " & Err.Description, vbCritical, "Limpar Dados"
End Sub

' ====================================================================
' PARSER XML EM VBA PURO (100% COMPÁTIVEL COM WINDOWS E MACOS)
' ====================================================================

Private Function LerArquivoTexto(ByVal caminho As String) As String
    Dim f As Integer
    Dim tamanho As Long
    Dim bytes() As Byte
    Dim s As String

    f = FreeFile
    Open caminho For Binary Access Read As #f
    tamanho = LOF(f)
    If tamanho > 0 Then
        ReDim bytes(1 To tamanho)
        Get #f, , bytes
        s = StrConv(bytes, vbUnicode)
    End If
    Close #f

    ' Remove UTF-8 BOM se existir
    If Left(s, 3) = Chr(239) & Chr(187) & Chr(191) Then s = Mid(s, 4)
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    LerArquivoTexto = s
End Function

Private Function ExtrairBloco(ByVal xmlStr As String, ByVal tagName As String) As String
    Dim p1 As Long, pGt As Long, p2 As Long
    Dim open1 As String, open2 As String, closeTag As String

    open1 = "<" & tagName & ">"
    open2 = "<" & tagName & " "
    closeTag = "</" & tagName & ">"

    p1 = InStr(1, xmlStr, open1, vbTextCompare)
    If p1 = 0 Then p1 = InStr(1, xmlStr, open2, vbTextCompare)
    If p1 = 0 Then Exit Function

    pGt = InStr(p1, xmlStr, ">")
    If pGt = 0 Then Exit Function

    p2 = InStr(pGt + 1, xmlStr, closeTag, vbTextCompare)
    If p2 = 0 Then Exit Function

    ExtrairBloco = Mid(xmlStr, pGt + 1, p2 - pGt - 1)
End Function

Private Function ExtrairTag(ByVal xmlStr As String, ByVal tagName As String) As String
    Dim v As String
    v = Trim(ExtrairBloco(xmlStr, tagName))
    v = Replace(v, "&amp;", "&")
    v = Replace(v, "&lt;", "<")
    v = Replace(v, "&gt;", ">")
    v = Replace(v, "&quot;", """")
    ExtrairTag = v
End Function

Private Function ExtrairItensDet(ByVal infNFe As String) As Collection
    Dim col As New Collection
    Dim pos As Long, p1 As Long, pGt As Long, p2 As Long

    pos = 1
    Do
        p1 = InStr(pos, infNFe, "<det ", vbTextCompare)
        If p1 = 0 Then p1 = InStr(pos, infNFe, "<det>", vbTextCompare)
        If p1 = 0 Then Exit Do

        pGt = InStr(p1, infNFe, ">")
        If pGt = 0 Then Exit Do

        p2 = InStr(pGt + 1, infNFe, "</det>", vbTextCompare)
        If p2 = 0 Then Exit Do

        col.Add Mid(infNFe, pGt + 1, p2 - pGt - 1)
        pos = p2 + 6
    Loop

    Set ExtrairItensDet = col
End Function

Private Function ToDoubleXML(ByVal s As String) As Double
    s = Trim(s)
    If s = "" Then
        ToDoubleXML = 0#
    Else
        ToDoubleXML = Val(Replace(s, ",", "."))
    End If
End Function

Private Function ApenasDigitos(ByVal s As String) As String
    Dim i As Long, ch As String, res As String
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch >= "0" And ch <= "9" Then res = res & ch
    Next i
    ApenasDigitos = res
End Function

Private Function MapOrigem(ByVal orig As String) As String
    Select Case Trim(orig)
        Case "0": MapOrigem = "0 - Nacional (exceto 3, 4, 5 e 8)"
        Case "1": MapOrigem = "1 - Estrangeira (Importação direta)"
        Case "2": MapOrigem = "2 - Estrangeira (Adquirida mercado interno)"
        Case "3": MapOrigem = "3 - Nacional (CI > 40% e <= 70%)"
        Case "4": MapOrigem = "4 - Nacional (PPB / ZFM / Lei Informática)"
        Case "5": MapOrigem = "5 - Nacional (CI <= 40%)"
        Case "6": MapOrigem = "6 - Estrangeira (Imp. direta s/ similar CAMEX)"
        Case "7": MapOrigem = "7 - Estrangeira (Merc. interno s/ similar CAMEX)"
        Case "8": MapOrigem = "8 - Nacional (CI > 70%)"
        Case Else: MapOrigem = "0 - Nacional (exceto 3, 4, 5 e 8)"
    End Select
End Function

Private Function MapCST(ByVal cst As String) As String
    Select Case Trim(cst)
        Case "00": MapCST = "00 - Tributada integralmente"
        Case "10": MapCST = "10 - Tributada e com cobrança de ICMS-ST"
        Case "20": MapCST = "20 - Com redução de base de cálculo"
        Case "30": MapCST = "30 - Isenta/NT com cobrança de ICMS-ST"
        Case "40": MapCST = "40 - Isenta"
        Case "41": MapCST = "41 - Não tributada"
        Case "50": MapCST = "50 - Suspensão"
        Case "51": MapCST = "51 - Diferimento"
        Case "60": MapCST = "60 - ICMS cobrado anteriormente por ST"
        Case "70": MapCST = "70 - Com redução de BC e cobrança de ICMS-ST"
        Case "90": MapCST = "90 - Outras"
        Case Else: MapCST = "Automático (Operação)"
    End Select
End Function

Private Function MapOperacao(ByVal cfop As String, ByVal crt As String, ByVal indIEDest As String, ByVal finNFe As String, ByVal indFinal As String, ByVal modBCST As String, ByVal vICMSST As Double) As String
    Dim c As String, isSN As Boolean
    c = Trim(cfop)
    isSN = (crt = "1" Or crt = "4")

    If Left(c, 1) = "7" Then
        MapOperacao = "Exportação Direta (Imune / Alíq. Zero)": Exit Function
    End If
    If Left(c, 1) = "3" Then
        If c = "3556" Or Trim(indFinal) = "1" Then MapOperacao = "Importação p/ Uso e Consumo (CFOP 3556)" Else MapOperacao = "Importação p/ Industrialização / Revenda"
        Exit Function
    End If

    Select Case c
        Case "5201", "6201", "5202", "6202", "5410", "6410", "5411", "6411"
            MapOperacao = "Devolução de Compra p/ Ind. ou Revenda": Exit Function
        Case "1201", "2201", "1202", "2202", "1410", "2410", "1411", "2411"
            MapOperacao = "Devolução de Venda (Entrada)": Exit Function
        Case "5901", "6901", "5915", "6915"
            MapOperacao = "Remessa p/ Industrialização / Conserto": Exit Function
        Case "1902", "2902", "1916", "2916"
            MapOperacao = "Retorno de Industrialização / Conserto": Exit Function
        Case "5151", "6151", "5152", "6152"
            MapOperacao = "Transferência entre Filiais (ADC 49)": Exit Function
        Case "5949", "6949"
            MapOperacao = "Venda de Sucata / Outras Saídas (CFOP 5949/6949)": Exit Function
    End Select

    ' Uso e Consumo com ICMS-ST (DIFAL-ST, modBCST = 6)
    If Trim(modBCST) = "6" Or (Trim(indFinal) = "1" And Trim(indIEDest) = "1" And (vICMSST > 0 Or c = "1407" Or c = "2407" Or c = "5401" Or c = "6401" Or c = "5403" Or c = "6403")) Then
        MapOperacao = "Compra p/ Uso e Consumo com ICMS-ST (DIFAL-ST)": Exit Function
    End If

    ' Uso e Consumo com DIFAL normal (sem ST retido)
    If Trim(indFinal) = "1" And Trim(indIEDest) = "1" And (c = "5101" Or c = "6101" Or c = "5102" Or c = "6102" Or c = "1556" Or c = "2556") Then
        If isSN Then MapOperacao = "Compra de Optante Simples Nacional (Uso/Consumo)" Else MapOperacao = "Compra p/ Uso e Consumo (c/ DIFAL)"
        Exit Function
    End If

    Select Case c
        Case "5401", "6401", "5403", "6403", "5405", "6404"
            MapOperacao = "Venda com Substituição Tributária (ICMS-ST)": Exit Function
        Case "1401", "2401", "1403", "2403", "1407", "2407"
            MapOperacao = "Compra de Mercadoria com ICMS-ST": Exit Function
        Case "1556", "2556"
            If isSN Then MapOperacao = "Compra de Optante Simples Nacional (Uso/Consumo)" Else MapOperacao = "Compra p/ Uso e Consumo (c/ DIFAL)"
            Exit Function
        Case "1551", "2551"
            MapOperacao = "Compra p/ Ativo Imobilizado (c/ DIFAL)": Exit Function
        Case "1101", "2101"
            If isSN Then MapOperacao = "Compra de Optante Simples Nacional (Ind./Revenda)" Else MapOperacao = "Compra p/ Industrialização"
            Exit Function
        Case "1102", "2102"
            If isSN Then MapOperacao = "Compra de Optante Simples Nacional (Ind./Revenda)" Else MapOperacao = "Compra p/ Comercialização / Revenda"
            Exit Function
        Case "6108", "6107"
            MapOperacao = "Venda p/ Não Contribuinte (Consumidor Final)": Exit Function
        Case "5101", "6101"
            If indIEDest = "9" Then MapOperacao = "Venda p/ Não Contribuinte (Consumidor Final)" Else MapOperacao = "Venda de Produção p/ Indústria / Revenda"
            Exit Function
        Case "5102", "6102"
            If indIEDest = "9" Then MapOperacao = "Venda p/ Não Contribuinte (Consumidor Final)" Else MapOperacao = "Venda de Mercadoria p/ Revenda"
            Exit Function
    End Select

    If Left(c, 1) = "1" Or Left(c, 1) = "2" Then
        If isSN Then MapOperacao = "Compra de Optante Simples Nacional (Ind./Revenda)" Else MapOperacao = "Compra p/ Comercialização / Revenda"
    Else
        MapOperacao = "Venda de Produção p/ Indústria / Revenda"
    End If
End Function

Public Sub SimularNCM_Pesquisado()
    Dim wsC As Worksheet, wsS As Worksheet
    Dim ncmLimpo As String
    On Error GoTo ErrHandler

    Set wsC = ThisWorkbook.Worksheets("Consulta NCM (Enquadramento)")
    Set wsS = ThisWorkbook.Worksheets("Simulador RT 2027")
    ncmLimpo = ApenasDigitos(CStr(wsC.Range("A7").Value))

    If Len(ncmLimpo) <> 8 Then
        MsgBox "Digite um NCM válido de 8 dígitos na célula azul A7 antes de simular.", vbExclamation, "Consulta NCM"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    wsS.Unprotect SENHA_PLANILHA
    wsS.Range("B23").Value = ncmLimpo
    wsS.EnableSelection = xlNoRestrictions
    wsS.Protect SENHA_PLANILHA
    Application.CalculateFull
    wsS.Activate
    wsS.Range("B23").Select
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not wsS Is Nothing Then
        wsS.EnableSelection = xlNoRestrictions
        wsS.Protect SENHA_PLANILHA
    End If
    Application.ScreenUpdating = True
    MsgBox "Erro ao enviar NCM para o Simulador: " & Err.Description, vbCritical, "Consulta NCM"
End Sub

Public Sub VoltarAoSimulador()
    ThisWorkbook.Worksheets("Simulador RT 2027").Activate
End Sub