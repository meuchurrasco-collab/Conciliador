Attribute VB_Name = "Módulo1"
Option Explicit

'================= CONFIG (V6) =================
Private Const TOL_PADRAO_V6 As Double = 0          ' comparação EXATA (centavos)
Private EXCLUIR_CONTAS_V6 As Variant               ' contas a ignorar em ambas as bases

'================= ENTRADA ÚNICA =================
Public Sub Executar_Geral_V6()
    On Error GoTo FIM_COM_ERRO
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    InitSkipList_V6
    Conciliar_V6
    CTH_Fluxo_V6

    MsgBox "Conciliação concluída (V6) com resumos, detalhamentos e CTH.", vbInformation

FIM:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

FIM_COM_ERRO:
    MsgBox "Erro: " & Err.Number & " - " & Err.Description, vbCritical
    Resume FIM
End Sub

'================= LISTA DE EXCLUSÃO =================
Private Sub InitSkipList_V6()
    Dim s As String
    s = "1230599002,1230604001,1230604002,1230604005,1230604007,1230604009,1230604999,1230704002,1240101997,1240301002,1240301003,1240301005,1240301997,1240501998,1240502998,1240504025,1240"
    s = s & _
        "504996,1240504997,1240504998,1240505001,1240601001,1240601002,1240601003,1240601004,1240601005,1240601006,1240601007,1240601998,1240601999,1240602001,1240602002,1240602003,12406020"
    s = s & _
        "04,1240602005,1240602999,1240603003,1240603004,1240603006,1240603007,1240603997,1240603998,1240603999,1240604001,1240604002,1240604003,1240604004,1240604005,1240604006,1240604007,1"
    s = s & _
        "240604998,1240604999,1240605001,1240605002,1240605003,1240605004,1240605005,1240605999,1240606003,1240606004,1240606006,1240606007,1240606997,1240606998,1240606999,1240607001,12406"
    s = s & _
        "07002,1240607003,1240607004,1240607005,1240607006,1240607007,1240607998,1240607999,1240608001,1240608002,1240608003,1240608004,1240608005,1240608999,1240609003,1240609004,124060900"
    s = s & _
        "6,1240609007,1240609997,1240609998,1240609999,1240901999,1240504017,1240301005,1240301996,1240301997"
    EXCLUIR_CONTAS_V6 = Split(s, ",")
End Sub

'================= HELPERS =================
Private Function PrepareSheet_V6(wb As Workbook, ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next: Set ws = wb.Worksheets(nm): On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = nm
    Else
        ws.Cells.Clear
    End If
    Set PrepareSheet_V6 = ws
End Function

Private Function SafeText_V6(v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then SafeText_V6 = "" Else SafeText_V6 = Trim$(CStr(v))
End Function

Private Function R2_V6(ByVal x As Double) As Double
    R2_V6 = Application.WorksheetFunction.Round(x, 2)
End Function

Private Function DigitsOnly_V6(s As String) As String
    Dim i As Long, ch As String, outS As String
    For i = 1 To Len(s)
      ch = Mid$(s, i, 1)
      If ch Like "#" Then outS = outS & ch
    Next
    DigitsOnly_V6 = outS
End Function

Private Function NormalizeContaNoPad_V6(v As Variant) As String
    Dim s As String: s = DigitsOnly_V6(SafeText_V6(v))
    Do While Len(s) > 0 And Left$(s, 1) = "0": s = Mid$(s, 2): Loop
    NormalizeContaNoPad_V6 = IIf(s = "", "(vazio)", s)
End Function

Private Function NormalizeClasse_V6(v As Variant) As String
    Dim s As String: s = DigitsOnly_V6(SafeText_V6(v))
    Do While Len(s) > 0 And Left$(s, 1) = "0": s = Mid$(s, 2): Loop
    NormalizeClasse_V6 = IIf(s = "", "(vazio)", s)
End Function

Private Function MoneyVal_V6(v As Variant) As Double
    Dim s As String, i As Long, decPos As Long, ch As String, t As String, neg As Boolean
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then MoneyVal_V6 = 0: Exit Function
    If (VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbSingle Or IsNumeric(v)) Then MoneyVal_V6 = R2_V6(CDbl(v)): Exit Function
    s = Trim$(CStr(v))
    s = Replace(UCase$(s), "R$", "")
    s = Replace(Replace(s, Chr$(160), ""), " ", "")
    If (InStr(s, "(") * InStr(s, ")") > 0) Or InStr(s, "-") Or InStr(s, "-") Or InStr(s, "–") Or InStr(s, "—") Then neg = True
    s = Replace(Replace(Replace(Replace(s, "-", ""), "-", ""), "–", ""), "—", "")
    s = Replace(Replace(s, "(", ""), ")", "")
    For i = Len(s) To 1 Step -1
        ch = Mid$(s, i, 1)
        If ch = "," Or ch = "." Then decPos = i: Exit For
    Next
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then
            t = t & ch
        ElseIf i = decPos And decPos > 0 Then
            t = t & "."
        End If
    Next
    If t = "" Then MoneyVal_V6 = 0 Else MoneyVal_V6 = R2_V6(CDbl(t))
    If neg Then MoneyVal_V6 = -MoneyVal_V6
End Function

Private Function FindColByHeader_V6(ws As Worksheet, ParamArray headers()) As Long
    Dim lastCol As Long, c As Long, h As Variant, t As String
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        t = UCase$(Trim$(CStr(ws.Cells(1, c).Value)))
        t = Replace(t, "Á", "A"): t = Replace(t, "Â", "A"): t = Replace(t, "Ã", "A")
        t = Replace(t, "É", "E"): t = Replace(t, "Ê", "E")
        t = Replace(t, "Í", "I"): t = Replace(t, "Ó", "O"): t = Replace(t, "Ô", "O")
        t = Replace(t, "Ú", "U"): t = Replace(t, "Ç", "C")
        For Each h In headers
            If InStr(t, UCase$(CStr(h))) > 0 Then FindColByHeader_V6 = c: Exit Function
        Next h
    Next c
    FindColByHeader_V6 = 0
End Function

Private Function SheetByHint_V6(wb As Workbook, ParamArray hints()) As Worksheet
    Dim sh As Worksheet, nm As String, h As Variant
    For Each sh In wb.Worksheets
        nm = LCase$(sh.Name)
        For Each h In hints
            If InStr(1, nm, LCase$(CStr(h)), vbTextCompare) > 0 Then Set SheetByHint_V6 = sh: Exit Function
        Next h
    Next sh
End Function

Private Sub ApplyBR_V6(rng As Range)
    On Error Resume Next
    rng.NumberFormatLocal = "#.##0,00"
    If Err.Number <> 0 Then Err.Clear: rng.NumberFormat = "#,##0.00"
End Sub

Private Sub ApplyDT_V6(rng As Range)
    On Error Resume Next
    rng.NumberFormatLocal = "dd/mm/aaaa"
    If Err.Number <> 0 Then Err.Clear: rng.NumberFormat = "dd/mm/yyyy"
End Sub

Private Sub FormatSheetExec_V6(ws As Worksheet, Optional freeze As Boolean = True)
    With ws.Rows(1)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(0, 48, 96)
    End With
    ws.Columns.AutoFit
    If freeze Then
        On Error Resume Next
        ws.Activate: ws.Range("A2").Select
        ActiveWindow.FreezePanes = False
        ActiveWindow.FreezePanes = True
        On Error GoTo 0
    End If
End Sub

'================= CONCILIAÇÃO =================
Private Sub Conciliar_V6()
    Dim wb As Workbook: Set wb = ActiveWorkbook

    '--- Config
    Dim wsCfg As Worksheet, TOL As Double
    On Error Resume Next: Set wsCfg = wb.Worksheets("Config_Conciliacao"): On Error GoTo 0
    If wsCfg Is Nothing Then
        Set wsCfg = wb.Worksheets.Add(Before:=wb.Worksheets(1))
        wsCfg.Name = "Config_Conciliacao"
        wsCfg.Range("A1:B1").Value = Array("Parâmetro", "Valor")
        wsCfg.Range("A2").Value = "Tolerancia": wsCfg.Range("B2").Value = TOL_PADRAO_V6
        wsCfg.Range("A3").Value = "Aba_Razao":  wsCfg.Range("B3").Value = ""
        wsCfg.Range("A4").Value = "Aba_SN3":    wsCfg.Range("B4").Value = ""
        wsCfg.Range("A5").Value = "Aba_Plano":  wsCfg.Range("B5").Value = ""
        wsCfg.Columns("A:B").AutoFit
    End If
    TOL = MoneyVal_V6(wsCfg.Range("B2").Value)

    '--- Localiza abas
    Dim wsR As Worksheet, wsS As Worksheet, wsP As Worksheet
    Dim nmR As String, nmS As String, nmP As String
    nmR = SafeText_V6(wsCfg.Range("B3").Value)
    nmS = SafeText_V6(wsCfg.Range("B4").Value)
    nmP = SafeText_V6(wsCfg.Range("B5").Value)
    If nmR <> "" Then On Error Resume Next: Set wsR = wb.Worksheets(nmR): On Error GoTo 0
    If nmS <> "" Then On Error Resume Next: Set wsS = wb.Worksheets(nmS): On Error GoTo 0
    If nmP <> "" Then On Error Resume Next: Set wsP = wb.Worksheets(nmP): On Error GoTo 0
    If wsR Is Nothing Then Set wsR = SheetByHint_V6(wb, "razao", "razão", "contabil")
    If wsS Is Nothing Then Set wsS = SheetByHint_V6(wb, "sn3")
    If wsR Is Nothing Or wsS Is Nothing Then Err.Raise 5, , "Verifique as abas do Razão e do SN3."

    '--- Dicionário de exclusão
    Dim skip As Object: Set skip = CreateObject("Scripting.Dictionary"): skip.CompareMode = 1
    Dim i As Long, ckey As String
    For i = LBound(EXCLUIR_CONTAS_V6) To UBound(EXCLUIR_CONTAS_V6)
        ckey = NormalizeContaNoPad_V6(EXCLUIR_CONTAS_V6(i))
        If ckey <> "" And Not skip.Exists(ckey) Then skip.Add ckey, True
    Next i

    '--- Base consolidada
    Dim wsBase As Worksheet: Set wsBase = PrepareSheet_V6(wb, "DadosConsolidados")
    wsBase.Range("A1:I1").Value = Array("Origem", "Conta", "Classe", "Historico", "Valor", "NomeConta", "ChaveConta", "Tolerancia", "Data")

    '--- SN3 (I conta, Q valor, BZ classe, F histórico, Dt.Aquis Ori)
    Dim cSConta As Long, cSClasse As Long, cSValor As Long, cSHist As Long, cSData As Long
    cSConta = FindColByHeader_V6(wsS, "CONTA CONTABIL", "CONTA CONTÁBIL", "CONTA"): If cSConta = 0 Then cSConta = 9
    cSClasse = FindColByHeader_V6(wsS, "CL VLR BEM", "CLASSE VALOR BEM", "CL VLR"):   If cSClasse = 0 Then cSClasse = 78
    cSValor = FindColByHeader_V6(wsS, "VAL ORIG M1", "VALOR ORIG M1"):                If cSValor = 0 Then cSValor = 17
    cSHist = FindColByHeader_V6(wsS, "HIST", "HISTORICO", "HISTÓRICO"):               If cSHist = 0 Then cSHist = 6
    cSData = FindColByHeader_V6(wsS, "DT.AQUIS ORI", "DT AQUIS", "DATA AQUIS")

    Dim r As Long, lastS As Long, out As Long, conta As String, classe As String, hist As String, dtV As Variant, v As Double
    out = 1
    lastS = wsS.Cells(wsS.Rows.Count, cSConta).End(xlUp).Row
    For r = 2 To lastS
        conta = NormalizeContaNoPad_V6(wsS.Cells(r, cSConta).Value)
        If Not skip.Exists(conta) Then
            classe = NormalizeClasse_V6(wsS.Cells(r, cSClasse).Value)
            hist = SafeText_V6(wsS.Cells(r, cSHist).Value)
            v = MoneyVal_V6(wsS.Cells(r, cSValor).Value)
            If cSData > 0 Then dtV = wsS.Cells(r, cSData).Value Else dtV = ""
            If conta <> "(vazio)" Or Abs(v) > 0 Then
                out = out + 1
                wsBase.Cells(out, 1).Value = "SN3"
                wsBase.Cells(out, 2).Value = conta
                wsBase.Cells(out, 3).Value = IIf(classe = "", "(vazio)", classe)
                wsBase.Cells(out, 4).Value = hist
                wsBase.Cells(out, 5).Value = v
                wsBase.Cells(out, 6).Value = ""
                wsBase.Cells(out, 7).Value = conta
                wsBase.Cells(out, 8).Value = TOL
                wsBase.Cells(out, 9).Value = dtV
            End If
        End If
    Next r

    '--- Razão (A conta, D histórico, I classe (sem pontos), J valor, Data)
    Dim cRConta As Long, cRHist As Long, cRClass As Long, cRValor As Long, cRData As Long
    cRConta = FindColByHeader_V6(wsR, "CONTA CONTABIL", "CONTA CONTÁBIL", "CONTA"): If cRConta = 0 Then cRConta = 1
    cRHist = FindColByHeader_V6(wsR, "HIST", "HISTORICO", "HISTÓRICO"):              If cRHist = 0 Then cRHist = 4
    cRClass = FindColByHeader_V6(wsR, "COD CL VAL", "CL VAL"):                       If cRClass = 0 Then cRClass = 9
    cRValor = FindColByHeader_V6(wsR, "SALDO ATUAL", "SALDOATUAL"):                  If cRValor = 0 Then cRValor = 10
    cRData = FindColByHeader_V6(wsR, "DATA", "DT.")
    Dim lastR As Long: lastR = wsR.Cells(wsR.Rows.Count, cRConta).End(xlUp).Row

    For r = 2 To lastR
        conta = NormalizeContaNoPad_V6(wsR.Cells(r, cRConta).Value)
        If Not skip.Exists(conta) Then
            classe = NormalizeClasse_V6(Replace(wsR.Cells(r, cRClass).Value, ".", ""))
            hist = SafeText_V6(wsR.Cells(r, cRHist).Value)
            v = MoneyVal_V6(wsR.Cells(r, cRValor).Value)
            If cRData > 0 Then dtV = wsR.Cells(r, cRData).Value Else dtV = ""
            If conta <> "(vazio)" Or Abs(v) > 0 Then
                out = out + 1
                wsBase.Cells(out, 1).Value = "Razão"
                wsBase.Cells(out, 2).Value = conta
                wsBase.Cells(out, 3).Value = IIf(classe = "", "(vazio)", classe)
                wsBase.Cells(out, 4).Value = hist
                wsBase.Cells(out, 5).Value = v
                wsBase.Cells(out, 6).Value = ""
                wsBase.Cells(out, 7).Value = conta
                wsBase.Cells(out, 8).Value = TOL
                wsBase.Cells(out, 9).Value = dtV
            End If
        End If
    Next r

    '--- Plano de contas (A conta / D nome)
    Dim wsP2 As Worksheet
    On Error Resume Next: Set wsP2 = SheetByHint_V6(wb, "plano"): On Error GoTo 0
    If Not wsP2 Is Nothing Then
        Dim dictNome As Object: Set dictNome = CreateObject("Scripting.Dictionary"): dictNome.CompareMode = 1
        Dim lastP As Long: lastP = wsP2.Cells(wsP2.Rows.Count, 1).End(xlUp).Row
        For r = 2 To lastP
            Dim c As String: c = NormalizeContaNoPad_V6(wsP2.Cells(r, 1).Value)
            If c <> "(vazio)" Then If Not dictNome.Exists(c) Then dictNome.Add c, SafeText_V6(wsP2.Cells(r, 4).Value)
        Next r
        Dim lastB As Long: lastB = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
        For r = 2 To lastB
            c = SafeText_V6(wsBase.Cells(r, 2).Value)
            If dictNome.Exists(c) Then wsBase.Cells(r, 6).Value = dictNome(c)
        Next r
    End If

    '--- Formatação base
    ApplyBR_V6 wsBase.Columns("E:E")
    ApplyDT_V6 wsBase.Columns("I:I")
    FormatSheetExec_V6 wsBase

    '--- Pivôs / Resumos / Detalhes
    CriarPivotPorConta_V6 wb, wsBase
    CriarPivotContaClasse_V6 wb, wsBase
    CriarResumoStatus_Conta_V6 wb, wsBase, TOL
    CriarResumoContaClasse_V6 wb, wsBase, TOL
    CriarListasContaClasse_V6 wb
    CriarCheck_Resumo_V6 wb, wsBase, wb.Worksheets("Resumo_Status")
    CriarDetalheNaoConcCC_V6 wb, wsBase, wb.Worksheets("Resumo_Conta_Classe")
    CriarDetalheNaoConcTodos_V6 wb, wsBase, wb.Worksheets("Resumo_Conta_Classe")
End Sub

'================= PIVÔS =================
Private Sub CriarPivotPorConta_V6(wb As Workbook, wsBase As Worksheet)
    Dim wsPv As Worksheet: Set wsPv = PrepareSheet_V6(wb, "Dinamica_Conta")
    wsPv.Range("A1").Value = "Conta nas linhas | Origem nas colunas | Soma de Valor"
    Dim lastRow As Long, lastCol As Long, src As Range
    lastRow = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    lastCol = wsBase.Cells(1, wsBase.Columns.Count).End(xlToLeft).Column
    Set src = wsBase.Range(wsBase.Cells(1, 1), wsBase.Cells(lastRow, lastCol))
    Dim pc As PivotCache, pt As PivotTable
    Set pc = wb.PivotCaches.Create(xlDatabase, src)
    Set pt = wsPv.PivotTables.Add(pc, wsPv.Range("A3"), "pvPorConta_V6")
    With pt
        .ClearAllFilters: .RowAxisLayout xlTabularRow: .RepeatAllLabels xlRepeatLabels
        .TableStyle2 = "PivotStyleDark5"
    End With
    With pt.PivotFields("Conta"):  .Orientation = xlRowField: .Position = 1: .Subtotals(1) = False: End With
    With pt.PivotFields("Origem"): .Orientation = xlColumnField: .Position = 1: End With
    Dim df As PivotField: Set df = pt.AddDataField(pt.PivotFields("Valor"), "Soma de Valor", xlSum)
    On Error Resume Next: df.NumberFormatLocal = "#.##0,00": If Err.Number <> 0 Then Err.Clear: df.NumberFormat = "#,##0.00"
    wsPv.Columns.AutoFit: FormatSheetExec_V6 wsPv, False
End Sub

Private Sub CriarPivotContaClasse_V6(wb As Workbook, wsBase As Worksheet)
    Dim wsPv As Worksheet: Set wsPv = PrepareSheet_V6(wb, "Dinamica_Conta_Classe")
    wsPv.Range("A1").Value = "Conta > Classe | Colunas = Origem | Soma de Valor"
    Dim lastRow As Long, lastCol As Long, src As Range
    lastRow = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    lastCol = wsBase.Cells(1, wsBase.Columns.Count).End(xlToLeft).Column
    Set src = wsBase.Range(wsBase.Cells(1, 1), wsBase.Cells(lastRow, lastCol))
    Dim pc As PivotCache, pt As PivotTable
    Set pc = wb.PivotCaches.Create(xlDatabase, src)
    Set pt = wsPv.PivotTables.Add(pc, wsPv.Range("A3"), "pvContaClasse_V6")
    With pt
        .ClearAllFilters: .RowAxisLayout xlTabularRow: .RepeatAllLabels xlRepeatLabels
        .TableStyle2 = "PivotStyleDark5"
    End With
    With pt.PivotFields("Conta"):  .Orientation = xlRowField: .Position = 1: .Subtotals(1) = True: End With
    With pt.PivotFields("Classe"): .Orientation = xlRowField: .Position = 2: .Subtotals(1) = False: End With
    With pt.PivotFields("Origem"): .Orientation = xlColumnField: .Position = 1: End With
    Dim df As PivotField: Set df = pt.AddDataField(pt.PivotFields("Valor"), "Soma de Valor", xlSum)
    On Error Resume Next: df.NumberFormatLocal = "#.##0,00": If Err.Number <> 0 Then Err.Clear: df.NumberFormat = "#,##0.00"
    wsPv.Columns.AutoFit: FormatSheetExec_V6 wsPv, False
End Sub

'================= RESUMOS =================
Private Sub CriarResumoStatus_Conta_V6(wb As Workbook, wsBase As Worksheet, ByVal TOL As Double)
    Dim dR As Object, dS As Object, dNome As Object, dKeys As Object
    Set dR = CreateObject("Scripting.Dictionary"): dR.CompareMode = 1
    Set dS = CreateObject("Scripting.Dictionary"): dS.CompareMode = 1
    Set dNome = CreateObject("Scripting.Dictionary"): dNome.CompareMode = 1
    Set dKeys = CreateObject("Scripting.Dictionary"): dKeys.CompareMode = 1

    Dim lastRow As Long: lastRow = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    Dim r As Long, origem As String, conta As String, nome As String, valor As Double
    For r = 2 To lastRow
        origem = CStr(wsBase.Cells(r, 1).Value)
        conta = CStr(wsBase.Cells(r, 2).Value)
        nome = CStr(wsBase.Cells(r, 6).Value)
        valor = MoneyVal_V6(wsBase.Cells(r, 5).Value)
        If origem = "Razão" Then
            If dR.Exists(conta) Then dR(conta) = R2_V6(dR(conta) + valor) Else dR.Add conta, valor
        ElseIf origem = "SN3" Then
            If dS.Exists(conta) Then dS(conta) = R2_V6(dS(conta) + valor) Else dS.Add conta, valor
        End If
        If Not dKeys.Exists(conta) Then dKeys.Add conta, True
        If nome <> "" And Not dNome.Exists(conta) Then dNome.Add conta, nome
    Next r

    Dim ws As Worksheet: Set ws = PrepareSheet_V6(wb, "Resumo_Status")
    ws.Range("A1:F1").Value = Array("Conta", "NomeConta", "SN3", "Razão", "Dif (Razão - SN3)", "Status")

    Dim k As Variant, rz As Double, s3 As Double, dif As Double, st As String, out As Long
    out = 1
    For Each k In dKeys.Keys
        rz = R2_V6(IIf(dR.Exists(k), dR(k), 0))
        s3 = R2_V6(IIf(dS.Exists(k), dS(k), 0))
        dif = R2_V6(rz - s3)
        If Abs(dif) <= TOL Then
            st = "Conciliado"
        ElseIf Abs(rz) <= TOL And Abs(s3) > TOL Then
            st = "Não conciliado — somente SN3"
        ElseIf Abs(s3) <= TOL And Abs(rz) > TOL Then
            st = "Não conciliado — somente Razão"
        Else
            st = "Não conciliado — diferença"
        End If
        out = out + 1
        ws.Cells(out, 1).Value = k
        ws.Cells(out, 2).Value = IIf(dNome.Exists(k), dNome(k), "")
        ws.Cells(out, 3).Value = s3
        ws.Cells(out, 4).Value = rz
        ws.Cells(out, 5).Value = dif
        ws.Cells(out, 6).Value = st
    Next k

    ApplyBR_V6 ws.Columns("C:E")
    FormatSheetExec_V6 ws
End Sub

Private Sub CriarResumoContaClasse_V6(wb As Workbook, wsBase As Worksheet, ByVal TOL As Double)
    Dim dR As Object, dS As Object, dNome As Object, dKeys As Object
    Set dR = CreateObject("Scripting.Dictionary"): dR.CompareMode = 1
    Set dS = CreateObject("Scripting.Dictionary"): dS.CompareMode = 1
    Set dNome = CreateObject("Scripting.Dictionary"): dNome.CompareMode = 1
    Set dKeys = CreateObject("Scripting.Dictionary"): dKeys.CompareMode = 1

    Dim lastRow As Long: lastRow = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    Dim r As Long, origem As String, conta As String, classe As String, nome As String, valor As Double, key As String
    For r = 2 To lastRow
        origem = CStr(wsBase.Cells(r, 1).Value)
        conta = CStr(wsBase.Cells(r, 2).Value)
        classe = CStr(wsBase.Cells(r, 3).Value)
        nome = CStr(wsBase.Cells(r, 6).Value)
        valor = MoneyVal_V6(wsBase.Cells(r, 5).Value)
        key = conta & "|" & classe
        If origem = "Razão" Then
            If dR.Exists(key) Then dR(key) = R2_V6(dR(key) + valor) Else dR.Add key, valor
        ElseIf origem = "SN3" Then
            If dS.Exists(key) Then dS(key) = R2_V6(dS(key) + valor) Else dS.Add key, valor
        End If
        If Not dKeys.Exists(key) Then dKeys.Add key, True
        If nome <> "" And Not dNome.Exists(conta) Then dNome.Add conta, nome
    Next r

    Dim ws As Worksheet: Set ws = PrepareSheet_V6(wb, "Resumo_Conta_Classe")
    ws.Range("A1:G1").Value = Array("Conta", "Classe", "NomeConta", "SN3", "Razão", "Dif (Razão - SN3)", "Status")

    Dim i As Long, arr() As String, rz As Double, s3 As Double, dif As Double, st As String, out As Long
    out = 1
    For i = 0 To dKeys.Count - 1
        arr = Split(dKeys.Keys()(i), "|")
        rz = R2_V6(IIf(dR.Exists(dKeys.Keys()(i)), dR(dKeys.Keys()(i)), 0))
        s3 = R2_V6(IIf(dS.Exists(dKeys.Keys()(i)), dS(dKeys.Keys()(i)), 0))
        dif = R2_V6(rz - s3)
        If Abs(dif) <= TOL Then
            st = "Conciliado"
        ElseIf Abs(rz) <= TOL And Abs(s3) > TOL Then
            st = "Não conciliado — somente SN3"
        ElseIf Abs(s3) <= TOL And Abs(rz) > TOL Then
            st = "Não conciliado — somente Razão"
        Else
            st = "Não conciliado — diferença"
        End If
        out = out + 1
        ws.Cells(out, 1).Value = arr(0)
        ws.Cells(out, 2).Value = arr(1)
        ws.Cells(out, 3).Value = IIf(dNome.Exists(arr(0)), dNome(arr(0)), "")
        ws.Cells(out, 4).Value = s3
        ws.Cells(out, 5).Value = rz
        ws.Cells(out, 6).Value = dif
        ws.Cells(out, 7).Value = st
    Next i

    ApplyBR_V6 ws.Columns("D:F")
    FormatSheetExec_V6 ws
End Sub

Private Sub CriarListasContaClasse_V6(wb As Workbook)
    Dim wsResCC As Worksheet
    On Error Resume Next: Set wsResCC = wb.Worksheets("Resumo_Conta_Classe"): On Error GoTo 0
    If wsResCC Is Nothing Then Exit Sub
    DerivarListas_CC_V6 wb, wsResCC, "Conciliadas_CC", "Conciliado"
    DerivarListas_CC_V6 wb, wsResCC, "Somente_SN3_CC", "Não conciliado — somente SN3"
    DerivarListas_CC_V6 wb, wsResCC, "Somente_Razao_CC", "Não conciliado — somente Razão"
    DerivarNaoConc_CC_V6 wb, wsResCC
End Sub

Private Sub DerivarListas_CC_V6(wb As Workbook, wsResCC As Worksheet, outName As String, filtroStatus As String)
    Dim ws As Worksheet: Set ws = PrepareSheet_V6(wb, outName)
    ws.Range("A1:G1").Value = Array("Conta", "Classe", "NomeConta", "SN3", "Razão", "Dif (Razão - SN3)", "Status")
    Dim lastR As Long, r As Long, out As Long: lastR = wsResCC.Cells(wsResCC.Rows.Count, 1).End(xlUp).Row
    out = 1
    For r = 2 To lastR
        If CStr(wsResCC.Cells(r, 7).Value) = filtroStatus Then
            out = out + 1
            ws.Range("A" & out & ":G" & out).Value = wsResCC.Range("A" & r & ":G" & r).Value
        End If
    Next r
    ApplyBR_V6 ws.Columns("D:F"): FormatSheetExec_V6 ws
End Sub

Private Sub DerivarNaoConc_CC_V6(wb As Workbook, wsResCC As Worksheet)
    Dim ws As Worksheet: Set ws = PrepareSheet_V6(wb, "Nao_Conciliadas_CC")
    ws.Range("A1:G1").Value = Array("Conta", "Classe", "NomeConta", "SN3", "Razão", "Dif (Razão - SN3)", "Status")
    Dim lastR As Long, r As Long, out As Long: lastR = wsResCC.Cells(wsResCC.Rows.Count, 1).End(xlUp).Row
    out = 1
    For r = 2 To lastR
        If CStr(wsResCC.Cells(r, 7).Value) <> "Conciliado" Then
            out = out + 1
            ws.Range("A" & out & ":G" & out).Value = wsResCC.Range("A" & r & ":G" & r).Value
        End If
    Next r
    ApplyBR_V6 ws.Columns("D:F"): FormatSheetExec_V6 ws
End Sub

'================= DETALHES NÃO CONCILIADOS =================
Private Sub CriarDetalheNaoConcCC_V6(wb As Workbook, wsBase As Worksheet, wsResCC As Worksheet)
    Const ST_SN3 As String = "Não conciliado — somente SN3"
    Const ST_RZ  As String = "Não conciliado — somente Razão"

    Dim onlySN3 As Object: Set onlySN3 = CreateObject("Scripting.Dictionary"): onlySN3.CompareMode = 1
    Dim onlyRZ  As Object: Set onlyRZ = CreateObject("Scripting.Dictionary"):   onlyRZ.CompareMode = 1

    Dim r As Long, lastR As Long, key As String
    lastR = wsResCC.Cells(wsResCC.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastR
        key = CStr(wsResCC.Cells(r, 1).Value) & "|" & CStr(wsResCC.Cells(r, 2).Value)
        If CStr(wsResCC.Cells(r, 7).Value) = ST_SN3 Then
            If Not onlySN3.Exists(key) Then onlySN3.Add key, True
        ElseIf CStr(wsResCC.Cells(r, 7).Value) = ST_RZ Then
            If Not onlyRZ.Exists(key) Then onlyRZ.Add key, True
        End If
    Next r

    Dim wsSN3 As Worksheet, wsRZ As Worksheet
    Set wsSN3 = PrepareSheet_V6(wb, "NaoConc_Lanc_SN3_CC")
    Set wsRZ = PrepareSheet_V6(wb, "NaoConc_Lanc_Razao_CC")
    wsSN3.Range("A1:I1").Value = Array("Origem", "Conta", "Classe", "Historico", "Valor", "NomeConta", "ChaveConta", "Tolerancia", "Data")
    wsRZ.Range("A1:I1").Value = wsSN3.Range("A1:I1").Value

    Dim outSN3 As Long, outRZ As Long, origem As String, conta As String, classe As String, chave As String
    outSN3 = 1: outRZ = 1
    lastR = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row

    For r = 2 To lastR
        origem = CStr(wsBase.Cells(r, 1).Value)
        conta = CStr(wsBase.Cells(r, 2).Value)
        classe = CStr(wsBase.Cells(r, 3).Value)
        chave = conta & "|" & classe
        If origem = "SN3" And onlySN3.Exists(chave) Then
            outSN3 = outSN3 + 1
            wsSN3.Range("A" & outSN3 & ":I" & outSN3).Value = wsBase.Range("A" & r & ":I" & r).Value
        ElseIf origem = "Razão" And onlyRZ.Exists(chave) Then
            outRZ = outRZ + 1
            wsRZ.Range("A" & outRZ & ":I" & outRZ).Value = wsBase.Range("A" & r & ":I" & r).Value
        End If
    Next r

    ApplyBR_V6 wsSN3.Columns("E:E"): ApplyBR_V6 wsRZ.Columns("E:E")
    ApplyDT_V6 wsSN3.Columns("I:I"): ApplyDT_V6 wsRZ.Columns("I:I")
    FormatSheetExec_V6 wsSN3: FormatSheetExec_V6 wsRZ
End Sub

' >>> esta rotina gera a NaoConc_Lanc_TODOS igual ao seu arquivo (colunas e soma "Soma (correta)")
Private Sub CriarDetalheNaoConcTodos_V6(wb As Workbook, wsBase As Worksheet, wsResCC As Worksheet, Optional ByVal nmALL As String = "NaoConc_Lanc_TODOS")
    Const ST_DIF As String = "Não conciliado — diferença"
    Const ST_SN3 As String = "Não conciliado — somente SN3"
    Const ST_RZ  As String = "Não conciliado — somente Razão"

    Dim wsALL As Worksheet: Set wsALL = PrepareSheet_V6(wb, nmALL)
    wsALL.Range("A1:N1").Value = Array("Origem", "Conta", "Classe", "Historico", "Valor", "NomeConta", "ChaveConta", "Tolerancia", "Data", "StatusCC", "Conta Completa", "Classe de Valores", "Status", "Soma (correta)")

    ' status por conta|classe
    Dim mapStatus As Object: Set mapStatus = CreateObject("Scripting.Dictionary"): mapStatus.CompareMode = 1
    Dim r As Long, lastR As Long, key As String, st As String
    lastR = wsResCC.Cells(wsResCC.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastR
        st = CStr(wsResCC.Cells(r, 7).Value)
        If st = ST_DIF Or st = ST_SN3 Or st = ST_RZ Then
            key = CStr(wsResCC.Cells(r, 1).Value) & "|" & CStr(wsResCC.Cells(r, 2).Value)
            If Not mapStatus.Exists(key) Then mapStatus.Add key, st
        End If
    Next r

    ' dicionário de nome de classe (se CTH existir – será preenchido mais adiante)
    Dim dNomeClasse As Object: Set dNomeClasse = CreateObject("Scripting.Dictionary"): dNomeClasse.CompareMode = 1

    ' copiar lançamentos + "Soma (correta)" + colunas extras
    Dim out As Long: out = 1
    Dim lastB As Long: lastB = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    Dim conta As String, classe As String, origem As String, v As Double, nomeConta As String

    For r = 2 To lastB
        conta = CStr(wsBase.Cells(r, 2).Value)
        classe = CStr(wsBase.Cells(r, 3).Value)
        key = conta & "|" & classe
        If mapStatus.Exists(key) Then
            origem = CStr(wsBase.Cells(r, 1).Value)
            v = MoneyVal_V6(wsBase.Cells(r, 5).Value)
            nomeConta = SafeText_V6(wsBase.Cells(r, 6).Value)
            out = out + 1
            ' copia A:I
            wsALL.Range("A" & out & ":I" & out).Value = wsBase.Range("A" & r & ":I" & r).Value
            ' StatusCC e Status
            wsALL.Cells(out, 10).Value = mapStatus(key)
            wsALL.Cells(out, 13).Value = mapStatus(key)
            ' Conta Completa
            wsALL.Cells(out, 11).Value = conta & " - " & nomeConta
            ' Classe de Valores (preenche depois, quando a base CTH estiver lida)
            wsALL.Cells(out, 12).Value = classe
            ' Soma (correta): mesma regra do seu arquivo
            Select Case mapStatus(key)
                Case ST_DIF
                    If origem = "Razão" Then
                        wsALL.Cells(out, 14).Value = R2_V6(v)
                    Else
                        wsALL.Cells(out, 14).Value = R2_V6(-v)
                    End If
                Case ST_SN3
                    wsALL.Cells(out, 14).Value = IIf(origem = "SN3", R2_V6(v), 0)
                Case ST_RZ
                    wsALL.Cells(out, 14).Value = IIf(origem = "Razão", R2_V6(v), 0)
            End Select
        End If
    Next r

    ' Linha TOTAL (como no seu arquivo)
    Dim lastOut As Long: lastOut = wsALL.Cells(wsALL.Rows.Count, 1).End(xlUp).Row
    wsALL.Cells(lastOut + 1, 13).Value = "TOTAL"
    wsALL.Cells(lastOut + 1, 14).FormulaR1C1 = "=SUM(R2C14:R" & lastOut & "C14)"

    ApplyBR_V6 wsALL.Columns("E:E")
    ApplyBR_V6 wsALL.Columns("N:N")
    ApplyDT_V6 wsALL.Columns("I:I")
    FormatSheetExec_V6 wsALL
End Sub

'================= CHECKS =================
Private Sub CriarCheck_Resumo_V6(wb As Workbook, wsBase As Worksheet, wsRes As Worksheet)
    Dim ws As Worksheet: Set ws = PrepareSheet_V6(wb, "CHECK_Resumo")
    ws.Range("A1:D1").Value = Array("Origem", "Total (origem)", "Total do Resumo", "Diferença")

    Dim lastB As Long: lastB = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    Dim totR As Double, totS As Double, r As Long, v As Double
    For r = 2 To lastB
        v = MoneyVal_V6(wsBase.Cells(r, 5).Value)
        If wsBase.Cells(r, 1).Value = "Razão" Then totR = R2_V6(totR + v)
        If wsBase.Cells(r, 1).Value = "SN3" Then totS = R2_V6(totS + v)
    Next r

    Dim sumR As Double, sumS As Double, lastR As Long
    lastR = wsRes.Cells(wsRes.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastR
        sumS = R2_V6(sumS + MoneyVal_V6(wsRes.Cells(r, 3).Value))
        sumR = R2_V6(sumR + MoneyVal_V6(wsRes.Cells(r, 4).Value))
    Next r

    ws.Range("A2").Value = "SN3 (Resumo_Status)":  ws.Range("B2").Value = totS: ws.Range("C2").Value = sumS: ws.Range("D2").FormulaR1C1 = "=RC[-2]-RC[-1]"
    ws.Range("A3").Value = "Razão (Resumo_Status)": ws.Range("B3").Value = totR: ws.Range("C3").Value = sumR: ws.Range("D3").FormulaR1C1 = "=RC[-2]-RC[-1]"
    ApplyBR_V6 ws.Columns("B:D")
    FormatSheetExec_V6 ws, False

    AUDIT_SINAIS_V6 wb, wsBase
End Sub

Private Sub AUDIT_SINAIS_V6(wb As Workbook, wsBase As Worksheet)
    Dim ws As Worksheet, lastRow As Long, r As Long
    Dim pR As Double, nR As Double, pS As Double, nS As Double, v As Double
    Set ws = PrepareSheet_V6(wb, "AUDIT_SINAIS")
    lastRow = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastRow
        v = MoneyVal_V6(wsBase.Cells(r, 5).Value)
        If wsBase.Cells(r, 1).Value = "Razão" Then
            If v >= 0 Then pR = pR + v Else nR = nR + v
        ElseIf wsBase.Cells(r, 1).Value = "SN3" Then
            If v >= 0 Then pS = pS + v Else nS = nS + v
        End If
    Next r
    ws.Range("A1:D1").Value = Array("Origem", "Positivos", "Negativos", "Total")
    ws.Range("A2").Value = "SN3":   ws.Range("B2").Value = pS: ws.Range("C2").Value = nS: ws.Range("D2").FormulaR1C1 = "=RC[-2]+RC[-1]"
    ws.Range("A3").Value = "Razão": ws.Range("B3").Value = pR: ws.Range("C3").Value = nR: ws.Range("D3").FormulaR1C1 = "=RC[-2]+RC[-1]"
    ApplyBR_V6 ws.Columns("B:D")
    FormatSheetExec_V6 ws, False
End Sub

'================= CTH =================
Private Sub CTH_Fluxo_V6()
    Dim wb As Workbook: Set wb = ActiveWorkbook
    Dim wsBase As Worksheet
    On Error Resume Next: Set wsBase = wb.Worksheets("DadosConsolidados"): On Error GoTo 0
    If wsBase Is Nothing Then Exit Sub

    Dim wsCTH As Worksheet: Set wsCTH = CTH_EnsureSheet_V6(wb)
    Dim dCTH As Object
    If Not wsCTH Is Nothing Then
        Set dCTH = CTH_ReadMap_V6(wsCTH)
    Else
        Set dCTH = Nothing
    End If

    Dim wsBaseCTH As Worksheet: Set wsBaseCTH = CTH_BuildBase_V6(wb, wsBase, dCTH)
    CTH_CreatePivot_V6 wb, wsBaseCTH
End Sub

Private Function CTH_EnsureSheet_V6(wb As Workbook) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next: Set ws = wb.Worksheets("CTH"): On Error GoTo 0
    If Not ws Is Nothing Then Set CTH_EnsureSheet_V6 = ws: Exit Function

    Dim f As Variant, wbSrc As Workbook
    f = Application.GetOpenFilename("Arquivos Excel (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", , "Selecione o arquivo de CTH (Classe ? Nome)")
    If VarType(f) = vbBoolean Then Set CTH_EnsureSheet_V6 = Nothing: Exit Function

    Set wbSrc = Workbooks.Open(CStr(f))
    wbSrc.Worksheets(1).Copy After:=wb.Worksheets(wb.Worksheets.Count)
    Set ws = wb.Worksheets(wb.Worksheets.Count): ws.Name = "CTH"
    wbSrc.Close SaveChanges:=False
    Set CTH_EnsureSheet_V6 = ws
End Function

Private Function CTH_ReadMap_V6(wsCTH As Worksheet) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = 1
    Dim cCod As Long, cNom As Long, r As Long, lastR As Long
    cCod = FindColByHeader_V6(wsCTH, "CLASSE", "COD", "CODIGO", "CÓDIGO", "COD CL VAL", "CL VLR BEM", "CLASSE VALOR")
    cNom = FindColByHeader_V6(wsCTH, "NOME", "DESCRICAO", "DESCRIÇÃO", "DESCR", "DENOMINAC", "NOME CLASSE")
    If cCod = 0 Or cNom = 0 Then Set CTH_ReadMap_V6 = d: Exit Function
    lastR = wsCTH.Cells(wsCTH.Rows.Count, cCod).End(xlUp).Row
    For r = 2 To lastR
        Dim k As String, v As String
        k = NormalizeClasse_V6(wsCTH.Cells(r, cCod).Value)
        v = SafeText_V6(wsCTH.Cells(r, cNom).Value)
        If k <> "" And k <> "(vazio)" Then If Not d.Exists(k) Then d.Add k, v
    Next r
    Set CTH_ReadMap_V6 = d
End Function

Private Function CTH_BuildBase_V6(wb As Workbook, wsBase As Worksheet, dCTH As Object) As Worksheet
    Dim ws As Worksheet: Set ws = PrepareSheet_V6(wb, "Base_CTH")
    ws.Range("A1:I1").Value = Array("Origem", "Conta", "NomeConta", "Classe", "NomeClasse", "Historico", "Data", "Valor", "Tolerancia")
    Dim lastR As Long, r As Long, out As Long, classe As String, nomeClasse As String
    lastR = wsBase.Cells(wsBase.Rows.Count, 1).End(xlUp).Row
    out = 1
    For r = 2 To lastR
        classe = NormalizeClasse_V6(wsBase.Cells(r, 3).Value)
        If Not dCTH Is Nothing And dCTH.Exists(classe) Then nomeClasse = dCTH(classe) Else nomeClasse = ""
        out = out + 1
        ws.Cells(out, 1).Value = wsBase.Cells(r, 1).Value
        ws.Cells(out, 2).Value = wsBase.Cells(r, 2).Value
        ws.Cells(out, 3).Value = wsBase.Cells(r, 6).Value
        ws.Cells(out, 4).Value = classe
        ws.Cells(out, 5).Value = nomeClasse
        ws.Cells(out, 6).Value = wsBase.Cells(r, 4).Value
        ws.Cells(out, 7).Value = wsBase.Cells(r, 9).Value
        ws.Cells(out, 8).Value = wsBase.Cells(r, 5).Value
        ws.Cells(out, 9).Value = wsBase.Cells(r, 8).Value
    Next r

    ApplyBR_V6 ws.Columns("H:H")
    ApplyDT_V6 ws.Columns("G:G")
    FormatSheetExec_V6 ws
    Set CTH_BuildBase_V6 = ws
End Function

Private Sub CTH_CreatePivot_V6(wb As Workbook, wsBaseCTH As Worksheet)
    Dim wsPv As Worksheet: Set wsPv = PrepareSheet_V6(wb, "Dinamica_CTH")
    wsPv.Range("A1").Value = "Conta > NomeConta > Classe > NomeClasse | Colunas = Origem | Soma de Valor"

    Dim lastR As Long, lastC As Long, src As Range
    lastR = wsBaseCTH.Cells(wsBaseCTH.Rows.Count, 1).End(xlUp).Row
    lastC = wsBaseCTH.Cells(1, wsBaseCTH.Columns.Count).End(xlToLeft).Column
    Set src = wsBaseCTH.Range(wsBaseCTH.Cells(1, 1), wsBaseCTH.Cells(lastR, lastC))

    Dim pc As PivotCache, pt As PivotTable
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=src)
    Set pt = wsPv.PivotTables.Add(PivotCache:=pc, TableDestination:=wsPv.Range("A3"), TableName:="pvCTH_V6")

    With pt
        .ClearAllFilters: .RowAxisLayout xlTabularRow: .RepeatAllLabels xlRepeatLabels
        .TableStyle2 = "PivotStyleDark5"
    End With
    With pt.PivotFields("Conta"):      .Orientation = xlRowField: .Position = 1: .Subtotals(1) = True: End With
    With pt.PivotFields("NomeConta"):  .Orientation = xlRowField: .Position = 2: .Subtotals(1) = False: End With
    With pt.PivotFields("Classe"):     .Orientation = xlRowField: .Position = 3: .Subtotals(1) = False: End With
    With pt.PivotFields("NomeClasse"): .Orientation = xlRowField: .Position = 4: .Subtotals(1) = False: End With
    With pt.PivotFields("Origem"):     .Orientation = xlColumnField: .Position = 1: End With
    Dim df As PivotField: Set df = pt.AddDataField(pt.PivotFields("Valor"), "Soma de Valor", xlSum)
    On Error Resume Next: df.NumberFormatLocal = "#.##0,00": If Err.Number <> 0 Then Err.Clear: df.NumberFormat = "#,##0.00"
    FormatSheetExec_V6 wsPv, False
End Sub


