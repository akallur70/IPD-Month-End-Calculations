Attribute VB_Name = "CoreProcessing"
Option Explicit

' =====================================================
' MODULE 2 - CORE PROCESSING
' CoreProcessing.bas
'
' Main data pipeline: builds FinalClean, runs Surgery
' Breakup, and enriches with Analytics.
' Depends on: SharedUtils
' =====================================================


' =====================================================
' RUN ALL
' =====================================================
Sub RunAll()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim currentModule As String
    On Error GoTo ErrorHandler

    currentModule = "Module 1: Building FinalClean"
    Application.StatusBar = "Running " & currentModule & "..."
    Call CreateAndUpdateFinalClean

    currentModule = "Module 2: Surgery Breakup"
    Application.StatusBar = "Running " & currentModule & "..."
    Call Module2_SurgeryBreakup_PRO

    currentModule = "Module 3: Analytics & Enrichment"
    Application.StatusBar = "Running " & currentModule & "..."
    Call Module3_FinalCleanAnalytics

    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

    MsgBox "All Modules Completed Successfully!" & vbNewLine & vbNewLine & _
           "  Module 1 : FinalClean Base Built" & vbNewLine & _
           "  Module 2 : Surgery Breakup Done" & vbNewLine & _
           "  Module 3 : Analytics & Enrichment Done", _
           vbInformation, "Lean Golden Base - Complete"

    Exit Sub

ErrorHandler:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "RunAll failed in: " & currentModule & vbNewLine & vbNewLine & _
           "Error " & Err.Number & ": " & Err.Description & vbNewLine & _
           "Source: " & Err.Source, _
           vbCritical, "RunAll Error"

End Sub


' =====================================================
' DIAGNOSTIC: STEP-BY-STEP RUNALL
' Run this instead of RunAll to find exactly which
' sub is failing. Each module runs independently and
' reports its own success or error.
' =====================================================
Sub RunAllDebug()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' --- Module 1 ---
    On Error GoTo M1Error
    Application.StatusBar = "Debug: Running Module 1..."
    Call CreateAndUpdateFinalClean
    MsgBox "Module 1 completed OK.", vbInformation, "Debug RunAll"
    GoTo RunM2

M1Error:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "FAILED in Module 1 (CreateAndUpdateFinalClean)" & vbNewLine & vbNewLine & _
           "Error " & Err.Number & ": " & Err.Description & vbNewLine & "Source: " & Err.Source, _
           vbCritical, "Debug - Module 1 Error"
    Exit Sub

RunM2:
    ' --- Module 2 ---
    On Error GoTo M2Error
    Application.StatusBar = "Debug: Running Module 2..."
    Call Module2_SurgeryBreakup_PRO
    MsgBox "Module 2 completed OK.", vbInformation, "Debug RunAll"
    GoTo RunM3

M2Error:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "FAILED in Module 2 (Module2_SurgeryBreakup_PRO)" & vbNewLine & vbNewLine & _
           "Error " & Err.Number & ": " & Err.Description & vbNewLine & "Source: " & Err.Source, _
           vbCritical, "Debug - Module 2 Error"
    Exit Sub

RunM3:
    ' --- Module 3 ---
    On Error GoTo M3Error
    Application.StatusBar = "Debug: Running Module 3..."
    Call Module3_FinalCleanAnalytics
    MsgBox "Module 3 completed OK.", vbInformation, "Debug RunAll"
    GoTo DebugDone

M3Error:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "FAILED in Module 3 (Module3_FinalCleanAnalytics)" & vbNewLine & vbNewLine & _
           "Error " & Err.Number & ": " & Err.Description & vbNewLine & "Source: " & Err.Source, _
           vbCritical, "Debug - Module 3 Error"
    Exit Sub

DebugDone:
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "All 3 Modules completed successfully in debug mode.", vbInformation, "Debug RunAll"

End Sub


' =====================================================
' MODULE 1 - CREATE AND UPDATE FINALCLEAN
' =====================================================
Sub CreateAndUpdateFinalClean()

    Dim wsData As Worksheet, wsFinal As Worksheet
    Dim lastRow As Long, lastFinalRow As Long
    Dim headers As Variant
    Dim idxData As Object
    Dim i As Long, cNum As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set wsData = ThisWorkbook.Sheets("Custom")
    Set idxData = BuildColIndex(wsData)

    On Error Resume Next
    Application.DisplayAlerts = False
    Worksheets("FinalClean").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsFinal = ThisWorkbook.Sheets.Add
    wsFinal.name = "FinalClean"
    wsFinal.Tab.Color = RGB(255, 204, 153)  ' Light orange — source/working sheet

    headers = Array("UHID", "PatientName", "BillNo", _
                "AdmissionDateTime", "DischargeDateTime", _
                "SubDepartmentName", "ServiceName", _
                "PerformingDoctorName", "ItemName", _
                "AdmittingDoctorName", "NetAmount")

    lastRow = wsData.Cells(wsData.Rows.Count, 1).End(xlUp).Row

    ' Copy UHID and PatientName into cols 1-2 as before,
    ' then skip col 3 (reserved for IPNo — filled from DSD later),
    ' then copy BillNo onward starting at col 4.
    Dim colOffset As Long: colOffset = 0
    For i = 0 To UBound(headers)
        cNum = ColNum(idxData, headers(i))
        If cNum > 0 Then
            ' After PatientName (index 1), shift destination +1 to leave col 3 for IPNo
            If i >= 2 Then colOffset = 1
            wsData.Range(wsData.Cells(1, cNum), wsData.Cells(lastRow, cNum)).Copy _
                wsFinal.Cells(1, i + 1 + colOffset)
        End If
    Next i

    ' Write IPNo header in col 3 (filled with data later in this sub)
    wsFinal.Cells(1, FC_IPNO).Value = "IPNo"

    lastFinalRow = wsFinal.Cells(wsFinal.Rows.Count, 1).End(xlUp).Row

    ' ---- Populate IPNo (col 3) from DSD sheet ----
    ' Build UHID|BillNo -> IPNo lookup from DSD col B (IPNo)
    Dim wsDSDfc As Worksheet
    On Error Resume Next
    Set wsDSDfc = ThisWorkbook.Sheets("DSD")
    On Error GoTo 0
    If Not wsDSDfc Is Nothing Then
        Dim dsdIPLastRow As Long
        dsdIPLastRow = wsDSDfc.Cells(wsDSDfc.Rows.Count, 1).End(xlUp).Row
        If dsdIPLastRow >= 2 Then
            ' Find UHID and Billno and IPNo columns in DSD
            Dim idxDSDfc As Object: Set idxDSDfc = BuildColIndex(wsDSDfc)
            Dim dsdcUHID  As Long: dsdcUHID = ColNum(idxDSDfc, "UHID")
            Dim dsdcBill  As Long: dsdcBill = ColNum(idxDSDfc, "Billno")
            Dim dsdcIPNo  As Long: dsdcIPNo = ColNum(idxDSDfc, "IPNo")
            Dim dsdIPLastCol As Long
            dsdIPLastCol = wsDSDfc.Cells(1, wsDSDfc.Columns.Count).End(xlToLeft).Column
            Dim dsdIPArr As Variant
            dsdIPArr = wsDSDfc.Range(wsDSDfc.Cells(1, 1), _
                                     wsDSDfc.Cells(dsdIPLastRow, dsdIPLastCol)).Value
            ' Build dict: UHID|Billno -> IPNo (first row wins)
            Dim dictIPNo As Object
            Set dictIPNo = CreateObject("Scripting.Dictionary")
            dictIPNo.CompareMode = 1
            Dim di As Long
            For di = 2 To dsdIPLastRow
                Dim ipKey As String
                ipKey = Trim(CStr(dsdIPArr(di, dsdcUHID))) & "|" & _
                        Trim(CStr(dsdIPArr(di, dsdcBill)))
                If ipKey <> "|" And Not dictIPNo.exists(ipKey) Then
                    dictIPNo(ipKey) = Trim(CStr(dsdIPArr(di, dsdcIPNo)))
                End If
            Next di
            ' Write IPNo into FinalClean col 3 for each data row
            For i = 2 To lastFinalRow
                Dim fcIPKey As String
                fcIPKey = Trim(CStr(wsFinal.Cells(i, FC_UHID).Value)) & "|" & _
                          Trim(CStr(wsFinal.Cells(i, FC_BILLNO).Value))
                If dictIPNo.exists(fcIPKey) Then
                    wsFinal.Cells(i, FC_IPNO).Value = dictIPNo(fcIPKey)
                End If
            Next i
        End If
    End If

    ' Strip asterisks from ItemName (FC_ITEMNAME = col 10)
    Dim cellVal As String
    For i = 2 To lastFinalRow
        cellVal = wsFinal.Cells(i, FC_ITEMNAME).Value
        If InStr(cellVal, "*") > 0 Then
            wsFinal.Cells(i, FC_ITEMNAME).Value = Trim(Replace(cellVal, "*", ""))
        End If
    Next i

    ' Sort by DischargeDateTime (col F = 6, formerly col E = 5)
    wsFinal.Sort.SortFields.Clear
    wsFinal.Sort.SortFields.Add key:=wsFinal.Range("F2:F" & lastFinalRow), Order:=xlAscending
    wsFinal.Sort.SetRange wsFinal.Range("A1:L" & lastFinalRow)
    wsFinal.Sort.Header = xlYes
    wsFinal.Sort.Apply

    ' FIX: IVF / Administration + Procedure Charges -> copy AdmDoc to PerfDoc
    lastFinalRow = wsFinal.Cells(wsFinal.Rows.Count, 1).End(xlUp).Row
    Dim subDept As String, svcName As String
    For i = 2 To lastFinalRow
        subDept = Trim(UCase(wsFinal.Cells(i, FC_SUBDEPT).Value))
        svcName = Trim(UCase(wsFinal.Cells(i, FC_SVCNAME).Value))
        If (subDept = SUBDEPT_IVF Or subDept = SUBDEPT_ADMINISTRATION) And _
           svcName = SVC_PROCEDURE_CHARGES Then
            wsFinal.Cells(i, FC_PERFDOC).Value = wsFinal.Cells(i, FC_ADMDOC).Value
        End If
    Next i

    ' FIX: Anaesthetist Fee -> Anesthesia Net
    Call FixAnaesthetistFeeServiceName(wsFinal)

    ' FIX: Consultations — align PerformingDoctorName to stripped ItemName
    Call FixConsultationPerformingDoctor(wsFinal)

    Call RemoveUHIDBillNoCancellations(wsFinal)
    Call AddBillSummaryRows(wsFinal)

    wsFinal.Columns.AutoFit

    ' State (ScreenUpdating, EnableEvents, Calculation) is managed
    ' by the RunAll orchestrator — do not restore here.

End Sub


' =====================================================
' MODULE 1 - REMOVE CANCELLATIONS
' =====================================================
Sub RemoveUHIDBillNoCancellations(wsFinal As Worksheet)

    Dim lastRow As Long, i As Long
    Dim key As String, amt As Double
    Dim dict As Object, delDict As Object
    Dim tmp As Variant, rList As Variant

    Set dict = CreateObject("Scripting.Dictionary")
    Set delDict = CreateObject("Scripting.Dictionary")

    lastRow = wsFinal.Cells(wsFinal.Rows.Count, 1).End(xlUp).Row

    For i = 2 To lastRow
        key = wsFinal.Cells(i, FC_UHID).Value & "|" & wsFinal.Cells(i, FC_BILLNO).Value
        amt = Round(val(wsFinal.Cells(i, FC_NETAMT).Value), 2)
        If Not dict.exists(key) Then dict.Add key, Array(0#, "")
        tmp = dict(key)
        tmp(0) = tmp(0) + amt
        tmp(1) = tmp(1) & i & ","
        dict(key) = tmp
    Next i

    For Each tmp In dict.Keys
        If Abs(dict(tmp)(0)) < 0.01 Then
            rList = Split(Left(dict(tmp)(1), Len(dict(tmp)(1)) - 1), ",")
            For i = 0 To UBound(rList)
                delDict(CLng(rList(i))) = True
            Next i
        End If
    Next tmp

    For i = lastRow To 2 Step -1
        If delDict.exists(i) Then wsFinal.Rows(i).Delete
    Next i

End Sub


' =====================================================
' MODULE 1 - ADD BILL SUMMARY ROWS
'
' OPTIMISATION (vs original):
'   - Cols 1 and 3 read into Variant array once before
'     the loop.  The boundary comparison (does this row
'     belong to a different bill than the next?) reads
'     from the array instead of making two COM calls per
'     row iteration.
'   - Final-row check uses the array ServiceName sentinel
'     (blank = already a summary row) instead of an
'     Interior.Color read.
'   - Row inserts and range writes still go to the sheet —
'     those are unavoidable mutations.
' =====================================================
Sub AddBillSummaryRows(ws As Worksheet)

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ' Read cols 1 (UHID), 4 (BillNo), 8 (ServiceName) — one COM call.
    ' ServiceName used as summary-row sentinel (blank on orange rows).
    Dim arr As Variant
    arr = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, FC_SVCNAME)).Value

    Dim i As Long

    ' Walk backward so row inserts don't shift the indices we haven't
    ' reached yet — same direction as original.
    For i = lastRow - 1 To 2 Step -1
        If CStr(arr(i, FC_UHID)) & CStr(arr(i, FC_BILLNO)) <> _
           CStr(arr(i + 1, FC_UHID)) & CStr(arr(i + 1, FC_BILLNO)) Then
            ws.Rows(i + 1).Insert
            ws.Range(ws.Cells(i + 1, 1), ws.Cells(i + 1, 6)).Value = _
                ws.Range(ws.Cells(i, 1), ws.Cells(i, 6)).Value
            ws.Cells(i + 1, FC_ADMDOC).Value = ws.Cells(i, FC_ADMDOC).Value
            With ws.Range(ws.Cells(i + 1, 1), ws.Cells(i + 1, FC_NETAMT))
                .Interior.Color = CLR_SUMMARY: .Font.Bold = True
            End With
        End If
    Next i

    ' Check whether the last data row already has a summary row beneath it.
    ' After inserts, re-read lastRow and use the ServiceName sentinel.
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Dim lastSvc As String
    lastSvc = Trim(CStr(ws.Cells(lastRow, FC_SVCNAME).Value))

    ' lastSvc blank means the last row IS already a summary row — nothing to do.
    If lastSvc <> "" Then
        ws.Rows(lastRow + 1).Insert
        ws.Range(ws.Cells(lastRow + 1, 1), ws.Cells(lastRow + 1, 6)).Value = _
            ws.Range(ws.Cells(lastRow, 1), ws.Cells(lastRow, 6)).Value
        ws.Cells(lastRow + 1, FC_ADMDOC).Value = ws.Cells(lastRow, FC_ADMDOC).Value
        With ws.Range(ws.Cells(lastRow + 1, 1), ws.Cells(lastRow + 1, FC_NETAMT))
            .Interior.Color = CLR_SUMMARY: .Font.Bold = True
        End With
    End If

End Sub


' =====================================================
' MODULE 1 - FIX CONSULTATION PERFORMING DOCTOR
'
' For every Consultations row, the ItemName holds the
' consulting doctor's name (e.g. "Dr. Varun Nivargi").
' The PerformingDoctorName should match that name once
' the "Dr."/"Dr " prefix is stripped.  When they differ
' the PerformingDoctorName is incorrect and must be
' overwritten with the stripped ItemName value.
'
' Optimisation: the sheet is read into a Variant array
' in a single call so the loop does zero COM reads.
' Only rows that actually need correction are written
' back, keeping write calls to a minimum.
'
' Runs BEFORE RemoveUHIDBillNoCancellations and
' AddBillSummaryRows so it never touches orange rows.
' =====================================================
Sub FixConsultationPerformingDoctor(ws As Worksheet)

    Dim lastRow  As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ' Read cols 7 (ServiceName), 8 (PerformingDoctorName),
    ' 9 (ItemName) into a single array — one COM call.
    Dim data As Variant
    data = ws.Range(ws.Cells(2, FC_SVCNAME), ws.Cells(lastRow, FC_ITEMNAME)).Value

    Dim fixCount As Long
    fixCount = 0

    Dim i      As Long
    Dim svc    As String
    Dim item   As String
    Dim perf   As String
    Dim stripped As String

    For i = 1 To UBound(data, 1)

        svc = Trim(UCase(CStr(data(i, 1))))   ' col 7 relative = index 1
        If svc = SVC_CONSULTATIONS Then

            item = Trim(CStr(data(i, 3)))      ' col 9 relative = index 3
            If item <> "" Then

                ' Reuse shared StripNamePrefix to remove "Dr." / "Dr "
                stripped = StripNamePrefix(item)
                If stripped <> "" Then

                    perf = Trim(CStr(data(i, 2)))   ' col 8 relative = index 2

                    ' Case-insensitive comparison — only fix when genuinely different
                    If UCase(perf) <> UCase(stripped) Then
                        ws.Cells(i + 1, FC_PERFDOC).Value = stripped   ' +1 because data starts at row 2
                        fixCount = fixCount + 1
                    End If

                End If
            End If
        End If

    Next i

End Sub


' =====================================================
' MODULE 1 - FIX SURGEON FEES SERVICE NAME
'
' Called at the END of Module3_FinalCleanAnalytics, after Surgery
' Breakup rows ("SurgeonFee Net") are already present in FinalClean.
'
' For every row where ServiceName = "Surgeons Fee" / "Surgeon Fees":
'   Pass 1 — scan the sheet for existing "SurgeonFee Net" rows and
'            build a dict of UHID|BillNo keys that already have one.
'   Pass 2 — for each "Surgeons Fee" row:
'     If bill already has SurgeonFee Net -> rename to "Asst Surgeon Charges Net"
'     If bill has no SurgeonFee Net      -> rename to "SurgeonFee Net"
'     In both cases copy ItemName (col 9) to PerformingDoctorName (col 8).
'
' Handles both "Surgeons Fee" and "Surgeon Fees" source spellings.
' =====================================================
Sub FixSurgeonFeesServiceName(ws As Worksheet)

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ' Read cols 1 (UHID), 4 (BillNo), 8 (ServiceName), 10 (ItemName) — one COM call
    Dim arr As Variant
    arr = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, FC_ITEMNAME)).Value

    ' Pass 1: build set of UHID|BillNo keys that already have SurgeonFee Net.
    ' These exist because Module2_SurgeryBreakup_PRO has already run.
    Dim dictHasSF As Object
    Set dictHasSF = CreateObject("Scripting.Dictionary")
    dictHasSF.CompareMode = 1

    Dim i As Long
    For i = 2 To lastRow
        If Trim(UCase(CStr(arr(i, FC_SVCNAME)))) = SVC_SURGEONFEE Then
            Dim sfKey As String
            sfKey = Trim(CStr(arr(i, FC_UHID))) & "|" & Trim(CStr(arr(i, FC_BILLNO)))
            dictHasSF(sfKey) = True
        End If
    Next i

    ' Pass 2: rename Surgeons Fee rows and copy ItemName -> PerformingDoctorName
    For i = 2 To lastRow
        Dim svcCheck As String
        svcCheck = Trim(UCase(CStr(arr(i, FC_SVCNAME))))
        If svcCheck = SVC_SURGEON_FEES Or svcCheck = SVC_SURGEONS_FEE Then
            Dim sfk2 As String
            sfk2 = Trim(CStr(arr(i, FC_UHID))) & "|" & Trim(CStr(arr(i, FC_BILLNO)))
            If dictHasSF.exists(sfk2) Then
                ' Bill already has a SurgeonFee Net row -> this is the assistant
                ws.Cells(i, FC_SVCNAME).Value = "Asst Surgeon Charges Net"
            Else
                ' No SurgeonFee Net yet -> this is the primary surgeon
                ws.Cells(i, FC_SVCNAME).Value = "SurgeonFee Net"
                dictHasSF(sfk2) = True
            End If
            ' In both cases: copy ItemName (FC_ITEMNAME) to PerformingDoctorName (FC_PERFDOC)
            ws.Cells(i, FC_PERFDOC).Value = Trim(CStr(arr(i, FC_ITEMNAME)))
        End If
    Next i

End Sub


' =====================================================
' MODULE 1 - FIX ANAESTHETIST FEE SERVICE NAME
'
' Renames every row where ServiceName = "Anaesthetist Fee"
' to "Anesthesia Net" so all downstream logic sees one
' consistent term regardless of billing system spelling.
'
' Runs BEFORE FixConsultationPerformingDoctor.
' =====================================================
Sub FixAnaesthetistFeeServiceName(ws As Worksheet)

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ' Read col 7 (ServiceName) into array — one COM call replaces
    ' the previous lastRow individual Cells(i,7).Value reads.
    ' Writes back only to the rows that actually need renaming.
    '
    ' NOTE: when lastRow = 2 (single data row) Excel returns a scalar
    ' Variant rather than a 2D array, so we force 2D with Transpose.
    Dim arr As Variant
    If lastRow = 2 Then
        ReDim arr(1 To 1, 1 To 1)
        arr(1, 1) = ws.Cells(2, FC_SVCNAME).Value
    Else
        arr = ws.Range(ws.Cells(2, FC_SVCNAME), ws.Cells(lastRow, FC_SVCNAME)).Value
    End If

    Dim i As Long
    For i = 1 To UBound(arr, 1)
        Dim anaSvcChk As String
        anaSvcChk = Trim(UCase(CStr(arr(i, 1))))
        If anaSvcChk = SVC_ANAESTHETIST_FEE Or anaSvcChk = SVC_ANAESTHESIST_FEE Then
            ws.Cells(i + 1, FC_SVCNAME).Value = "Anesthesia Net"   ' +1 because arr starts at row 2
        End If
    Next i

End Sub



' =====================================================
' MODULE 1 - COLUMN K GROUP SUM
' Sums NetAmount for each bill group and writes the
' total into the orange summary row (Col K).
'
' OPTIMISATION (vs original):
'   - Cols 1, 3, 7, 11 read into Variant array: one COM call.
'   - Single forward O(n) pass replaces the nested O(n²)
'     loop (outer forward scan + inner backward Do While
'     per summary row to find group start).
'   - Summary row detection uses blank ServiceName (col 7)
'     as the sentinel — same approach as Module3 — so zero
'     Interior.Color reads are needed.
'   - Group boundary tracked by a running groupStart variable
'     updated each time a summary row is written.
' =====================================================
Sub SumAboveBlankCells(ws As Worksheet)

    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ' Read cols 1 (UHID), 8 (ServiceName), 12 (NetAmount) into a single array — one COM call.
    Dim arr As Variant
    arr = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, FC_NETAMT)).Value

    Dim i          As Long
    Dim total      As Double
    Dim groupStart As Long: groupStart = 2

    For i = 2 To lastRow
        ' Summary row sentinel: ServiceName (col FC_SVCNAME=8) is blank
        If Trim(CStr(arr(i, FC_SVCNAME))) = "" And Trim(CStr(arr(i, FC_UHID))) <> "" Then
            ' Sum col FC_NETAMT=12 for all data rows in this group
            total = 0
            Dim j As Long
            For j = groupStart To i - 1
                ' Data rows have non-blank ServiceName
                If Trim(CStr(arr(j, FC_SVCNAME))) <> "" Then
                    If IsNumeric(arr(j, FC_NETAMT)) Then
                        total = total + CDbl(arr(j, FC_NETAMT))
                    End If
                End If
            Next j
            ws.Cells(i, FC_NETAMT).Value = total
            groupStart = i + 1
        End If
    Next i

End Sub


' =====================================================
' MODULE 2 - SURGERY BREAKUP PRO
' =====================================================
Sub Module2_SurgeryBreakup_PRO()

    Dim wsF As Worksheet, wsB As Worksheet
    Dim lastF As Long, lastB As Long
    Dim i As Long, r As Long
    Dim key As String
    Dim dict As Object, idxBreak As Object
    Dim uhid As String, billNo As String, surgName As String
    Dim surgNet As Double, anaNet As Double, otNet As Double, asstNet As Double
    Dim bUHID As Long, bInvoice As Long, bSurgName As Long
    Dim bAnaDoc As Long, bAsstDoc As Long, bSurgDoc As Long
    Dim bSurgNet As Long, bAnaNet As Long, bOTNet As Long, bOTGasNet As Long, bAsstNet As Long
    Dim bEmergNet As Long
    Dim bSurgLevel As Long

    Set wsF = ThisWorkbook.Sheets("FinalClean")
    Set wsB = ThisWorkbook.Sheets("Breakup")
    Set idxBreak = BuildColIndex(wsB)

    ' Ensure Surgery Level header exists in Breakup col R (18)
    If Trim(CStr(wsB.Cells(1, 18).Value)) = "" Then
        wsB.Cells(1, 18).Value = "Surgery Level"
    End If

    ' Resolve column positions — guard against missing headers so a
    ' mis-spelled or absent column gives a clear message rather than
    ' leaving Excel with screen-updating off and calculation manual.
    On Error Resume Next
    bUHID = ColNum(idxBreak, "UHID")
    bInvoice = ColNum(idxBreak, "InvoiceNo")
    bSurgName = ColNum(idxBreak, "SurgeryName")
    bAnaDoc = ColNum(idxBreak, "AnesthetistName")
    bAsstDoc = ColNum(idxBreak, "Asst.Surgeon")
    bSurgDoc = ColNum(idxBreak, "SurgeryDoctorName")
    bSurgNet = ColNum(idxBreak, "SurgeonFee Net")
    bAnaNet = ColNum(idxBreak, "Anesthesia Net")
    bOTNet = ColNum(idxBreak, "OTCharges Net")
    bOTGasNet = ColNum(idxBreak, "OTGasCharges Net")
    bAsstNet = ColNum(idxBreak, "AsstSurgeonCharges Net")
    On Error GoTo 0

    ' EmergencyCharges Net is optional — not all Breakup sheets include it.
    ' Resolve separately after the guard so its absence never blocks the sub.
    On Error Resume Next
    bEmergNet = ColNum(idxBreak, "EmergencyCharges Net")
    On Error GoTo 0

    ' Surgery Level is in Breakup col R (18) — used by position,
    ' not by header name, so the column name in Breakup does not matter.
    bSurgLevel = 18

    If bUHID = 0 Or bInvoice = 0 Or bSurgName = 0 Or _
       bSurgDoc = 0 Or bSurgNet = 0 Or bAnaNet = 0 Or _
       bOTNet = 0 Or bOTGasNet = 0 Or bAsstNet = 0 Then
        MsgBox "Module2 (Surgery Breakup): one or more required columns not found in the Breakup sheet." & _
               vbNewLine & vbNewLine & _
               "Expected headers: UHID, InvoiceNo, SurgeryName, SurgeryDoctorName," & vbNewLine & _
               "  AnesthetistName, Asst.Surgeon, SurgeonFee Net, Anesthesia Net," & vbNewLine & _
               "  OTCharges Net, OTGasCharges Net, AsstSurgeonCharges Net." & vbNewLine & vbNewLine & _
               "Check the Breakup sheet header row spelling and re-upload.", _
               vbExclamation, "Surgery Breakup — Missing Columns"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    lastB = wsB.Cells(wsB.Rows.Count, bInvoice).End(xlUp).Row
    lastF = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row   ' MUST be set before the expansion loop

    ' ---- Build SurgeryLevel dict keyed by UHID|InvoiceNo ----
    ' One Surgery Level value per bill — first non-blank wins.
    ' Written only to the orange summary row after all row inserts.
    Dim dictSurgLevel As Object
    Set dictSurgLevel = CreateObject("Scripting.Dictionary")
    dictSurgLevel.CompareMode = 1

    Set dict = CreateObject("Scripting.Dictionary")
    For r = 2 To lastB
        key = Trim(wsB.Cells(r, bUHID).Value) & "|" & _
              Trim(wsB.Cells(r, bInvoice).Value) & "|" & _
              Trim(wsB.Cells(r, bSurgName).Value)
        If Not dict.exists(key) Then
            Dim newBreakupCol As Collection
            Set newBreakupCol = New Collection
            dict.Add key, newBreakupCol
        End If
        dict(key).Add r

        ' Accumulate SurgeryLevel — first non-blank per UHID|BillNo
        If bSurgLevel > 0 Then
            Dim slKey As String
            slKey = Trim(wsB.Cells(r, bUHID).Value) & "|" & _
                    Trim(wsB.Cells(r, bInvoice).Value)
            If Not dictSurgLevel.exists(slKey) Then
                Dim slVal As String
                slVal = Trim(CStr(wsB.Cells(r, bSurgLevel).Value))
                If slVal <> "" Then dictSurgLevel(slKey) = slVal
            End If
        End If
    Next r

    For i = lastF To 2 Step -1
        If UCase(Trim(wsF.Cells(i, FC_SVCNAME).Value)) = "SURGERY" Then
            uhid = Trim(wsF.Cells(i, FC_UHID).Value)
            billNo = Trim(wsF.Cells(i, FC_BILLNO).Value)
            surgName = Trim(wsF.Cells(i, FC_ITEMNAME).Value)
            key = uhid & "|" & billNo & "|" & surgName

            If dict.exists(key) Then
                Dim breakupRows As Collection
                Set breakupRows = dict(key)

                If breakupRows.Count = 0 Then GoTo NextSurgery

                r = breakupRows(breakupRows.Count)
                breakupRows.Remove breakupRows.Count

                surgNet = val(wsB.Cells(r, bSurgNet).Value)
                anaNet = val(wsB.Cells(r, bAnaNet).Value)
                otNet = val(wsB.Cells(r, bOTNet).Value)
                Dim otGasNet As Double: otGasNet = val(wsB.Cells(r, bOTGasNet).Value)
                asstNet = val(wsB.Cells(r, bAsstNet).Value)

                wsF.Cells(i, FC_SVCNAME).Value = "SurgeonFee Net"
                wsF.Cells(i, FC_PERFDOC).Value = wsB.Cells(r, bSurgDoc).Value
                wsF.Cells(i, FC_NETAMT).Value = surgNet

                wsF.Rows(i + 1).Insert
                wsF.Range(wsF.Cells(i, 1), wsF.Cells(i, FC_ADMDOC)).Copy wsF.Cells(i + 1, 1)
                wsF.Cells(i + 1, FC_SVCNAME).Value = "Anesthesia Net"
                wsF.Cells(i + 1, FC_PERFDOC).Value = wsB.Cells(r, bAnaDoc).Value
                wsF.Cells(i + 1, FC_NETAMT).Value = anaNet

                wsF.Rows(i + 2).Insert
                wsF.Range(wsF.Cells(i, 1), wsF.Cells(i, FC_ADMDOC)).Copy wsF.Cells(i + 2, 1)
                wsF.Cells(i + 2, FC_SVCNAME).Value = "OTCharges Net"
                wsF.Cells(i + 2, FC_PERFDOC).Value = "INHOUSE"
                wsF.Cells(i + 2, FC_NETAMT).Value = otNet

                wsF.Rows(i + 3).Insert
                wsF.Range(wsF.Cells(i, 1), wsF.Cells(i, FC_ADMDOC)).Copy wsF.Cells(i + 3, 1)
                wsF.Cells(i + 3, FC_SVCNAME).Value = "OTGasCharges Net"
                wsF.Cells(i + 3, FC_PERFDOC).Value = "INHOUSE"
                wsF.Cells(i + 3, FC_NETAMT).Value = otGasNet

                wsF.Rows(i + 4).Insert
                wsF.Range(wsF.Cells(i, 1), wsF.Cells(i, FC_ADMDOC)).Copy wsF.Cells(i + 4, 1)
                wsF.Cells(i + 4, FC_SVCNAME).Value = "Asst Surgeon Charges Net"
                wsF.Cells(i + 4, FC_PERFDOC).Value = wsB.Cells(r, bAsstDoc).Value
                wsF.Cells(i + 4, FC_NETAMT).Value = asstNet

                ' Insert EmergencyCharges Net row only when the column exists
                ' and the value for this row is non-zero.
                If bEmergNet > 0 Then
                    Dim emergNet As Double: emergNet = val(wsB.Cells(r, bEmergNet).Value)
                    If emergNet <> 0 Then
                        wsF.Rows(i + 5).Insert
                        wsF.Range(wsF.Cells(i, 1), wsF.Cells(i, FC_ADMDOC)).Copy wsF.Cells(i + 5, 1)
                        wsF.Cells(i + 5, 7).Value = "EmergencyCharges Net"
                        wsF.Cells(i + 5, 8).Value = "INHOUSE"
                        wsF.Cells(i + 5, 11).Value = emergNet
                    End If
                End If
            End If
        End If
NextSurgery:
    Next i

    ' Re-sum Col K group totals now that Surgery Breakup rows are inserted.
    Call SumAboveBlankCells(wsF)

    ' ---- Write Surgery Level to orange summary rows ----
    ' Scan FinalClean bottom-to-top; for each summary row (blank col 7),
    ' look up UHID|BillNo in dictSurgLevel and write to FC_SURGERYLEVEL.
    If dictSurgLevel.Count > 0 Then
        Dim slR As Long
        For slR = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row To 2 Step -1
            If Trim(wsF.Cells(slR, FC_SVCNAME).Value) = "" Then
                Dim slBk As String
                slBk = Trim(wsF.Cells(slR, FC_UHID).Value) & "|" & _
                       Trim(wsF.Cells(slR, FC_BILLNO).Value)
                If dictSurgLevel.exists(slBk) Then
                    wsF.Cells(slR, FC_SURGERYLEVEL).Value = dictSurgLevel(slBk)
                End If
            End If
        Next slR
    End If

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub


' =====================================================
' MODULE 3 - FINALCLEAN ANALYTICS
' =====================================================
Sub Module3_FinalCleanAnalytics()

    Dim wsF As Worksheet, wsIP As Worksheet, wsDSD As Worksheet
    Dim lastRow As Long, i As Long, j As Long, startRow As Long
    Dim uhid As String, billNo As String
    Dim isSummary As Boolean
    Dim firstNewCol As Long, headers As Variant
    Dim idxIP As Object, idxDSD As Object

    Set wsF = Sheets(SHEET_FINALCLEAN)
    Set wsIP = Sheets("IP Bill")
    Set wsDSD = Sheets("DSD")
    Set idxIP = BuildColIndex(wsIP)
    Set idxDSD = BuildColIndex(wsDSD)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    lastRow = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row
    firstNewCol = 13

    headers = Array( _
        "Surgeon Doc Share", "Asst. Doc Share", _
        "Primary Consultations", "Cross Visits", _
        "Pharmacy Amounts", "Implant Charges", _
        "Radiology Services", "Laboratory Services", _
        "OT Charges", "Anaesthesia Charges", _
        "Admin Charges", _
        "Case Type", "Doc Speciality", "BedType", _
        "Surgery Level", "Discharge Bed", "Discharge Ward", _
        "LOS", "Gross Amount", "Discount", _
        "Net Amount", "Total Collection", _
        "Bill Type", "Individual Due", _
        "Company Due", "Company Name")

    For i = 0 To UBound(headers)
        wsF.Cells(1, firstNewCol + i).Value = headers(i)
        wsF.Columns(firstNewCol + i).Interior.Color = CLR_ANLY_HDR
    Next i

    ' --- Read FinalClean cols 1-11 into array: one COM call ---
    ' All reads in the classification loop below use this array.
    ' Eliminates ~(lastRow × 7) individual COM reads.
    Dim fcArr As Variant
    fcArr = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRow, FC_NETAMT)).Value

    ' Build IP Bill dictionary once — O(m) — before the summary loop.
    Dim dictIPBill As Object
    Set dictIPBill = BuildIPBillDict(wsIP, idxIP)

    ' Hoist GetSurgicalServiceNames() outside both loops.
    Dim surgSvcs As Variant: surgSvcs = GetSurgicalServiceNames()

    ' dictHasSurgical built in the classification loop below.
    ' Replaces Application.CountIfs per bill in the summary loop.
    Dim dictHasSurgical As Object
    Set dictHasSurgical = CreateObject("Scripting.Dictionary")
    dictHasSurgical.CompareMode = 1

    ' -------------------------------------------------------
    ' ROW LEVEL CLASSIFICATION
    ' All reads from fcArr (array). Writes still go to sheet
    ' individually — they are sparse (one target column per
    ' matching row) so a write-back array gives no advantage.
    '
    ' Summary row detection: col 7 (ServiceName) is blank on
    ' orange summary rows — no Interior.Color read needed.
    ' -------------------------------------------------------
    For i = 2 To lastRow
        Dim svc    As String: svc = Trim(UCase(CStr(fcArr(i, FC_SVCNAME))))
        Dim doc    As String: doc = Trim(CStr(fcArr(i, FC_PERFDOC)))
        Dim admDoc As String: admDoc = Trim(CStr(fcArr(i, FC_ADMDOC)))
        Dim netAmt As Double: netAmt = val(fcArr(i, FC_NETAMT))

        ' Blank ServiceName identifies an orange summary row
        isSummary = (svc = "")

        If Not isSummary Then
            ' Build surgical flag dict — O(1) dict write per surgical row,
            ' replaces per-bill CountIfs in the summary loop.
            Dim ckS As String
            ckS = Trim(CStr(fcArr(i, FC_UHID))) & "|" & _
                  Trim(CStr(fcArr(i, FC_BILLNO)))
            If Not dictHasSurgical.exists(ckS) Then
                Dim ss As Variant
                For Each ss In surgSvcs
                    If svc = UCase(CStr(ss)) Then
                        dictHasSurgical(ckS) = True
                        Exit For
                    End If
                Next ss
            End If

            Select Case svc
                Case SVC_SURGEONFEE
                    If doc = admDoc Then wsF.Cells(i, 13).Value = netAmt
                Case SVC_ASST_SURGEON
                    wsF.Cells(i, 14).Value = netAmt
                Case SVC_CONSULTATIONS
                    If doc = admDoc Then
                        wsF.Cells(i, 15).Value = netAmt
                    Else
                        wsF.Cells(i, 16).Value = netAmt
                    End If
                Case SVC_PHARMACY
                    wsF.Cells(i, 17).Value = netAmt
                Case SVC_OTHER_CHARGES
                    Dim itmChk As String
                    itmChk = Trim(UCase(CStr(fcArr(i, FC_ITEMNAME))))
                    If itmChk = ITEM_PHARMACY_CHARGES Or itmChk = ITEM_PHARMACY Then
                        wsF.Cells(i, 17).Value = netAmt
                    End If
                Case SVC_RADIOLOGY
                    wsF.Cells(i, 19).Value = netAmt
                Case SVC_LABORATORY
                    wsF.Cells(i, 20).Value = netAmt
                Case SVC_OTCHARGES
                    wsF.Cells(i, 21).Value = netAmt
                Case SVC_ANESTHESIA
                    wsF.Cells(i, 22).Value = netAmt
            End Select

            ' Implant check — separate from the Select Case
            If Trim(UCase(CStr(fcArr(i, FC_ITEMNAME)))) = ITEM_IMPLANT_CHARGES Then
                wsF.Cells(i, 18).Value = netAmt
            End If

            ' Admin Charges — written to col FC_ADMIN_CHARGES for rows where ItemName matches
            If Trim(UCase(CStr(fcArr(i, FC_ITEMNAME)))) = ITEM_ADMIN_CHARGES Then
                wsF.Cells(i, FC_ADMIN_CHARGES).Value = netAmt
            End If
        End If
    Next i

    ' -------------------------------------------------------
    ' SUMMARY ROW TOTALS + IP BILL LOOKUP
    ' Application.Sum over a range is a single formula-engine
    ' call — not a row-by-row COM read — so it stays.
    ' uhid / billNo reads from fcArr (array, not sheet).
    ' isSummary detection via blank ServiceName (no colour read).
    ' -------------------------------------------------------
    startRow = 2
    For i = 2 To lastRow
        isSummary = (Trim(CStr(fcArr(i, FC_SVCNAME))) = "")
        If isSummary Then
            For j = 13 To FC_ADMIN_CHARGES
                wsF.Cells(i, j).Value = _
                    Application.Sum(wsF.Range(wsF.Cells(startRow, j), wsF.Cells(i - 1, j)))
            Next j

            uhid = Trim(CStr(fcArr(i, FC_UHID)))
            billNo = Trim(CStr(fcArr(i, FC_BILLNO)))

            ' O(1) dict lookup — no CountIfs sheet call
            Dim billKey As String: billKey = uhid & "|" & billNo
            wsF.Cells(i, 24).Value = IIf(dictHasSurgical.exists(billKey), "Surgical", "Medical")

            ' O(1) IP Bill lookup — no FillFromIPBill scan
            Call WriteIPBillToRow(wsF, i, uhid, billNo, dictIPBill)
            startRow = i + 1
        End If
    Next i

    Call ApplyFullGrid(wsF)
    Call ExtendSummaryFormatting(wsF)
    Call FillSurgerySummaryNames(wsF)
    Call FormatFinalCleanHeaders(wsF)
    Call UpdateDischargeDetailsFromDSD(wsF, wsDSD, idxDSD)

    ' FIX: Surgeons Fee -> SurgeonFee Net or Asst Surgeon Charges Net per bill.
    ' Runs last so that SurgeonFee Net rows from Surgery Breakup already exist
    ' and Pass 1 can correctly detect which bills already have a primary surgeon.
    Call FixSurgeonFeesServiceName(wsF)

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub


' =====================================================
' MODULE 3 - BUILD IP BILL DICTIONARY
'
' Indexes the IP Bill sheet into a dictionary in one
' O(m) pass. Called once before the summary row loop.
'
' Key   = "RegNo|InvNo"  (case-insensitive)
' Value = 9-element array:
'   0=DoctorSpeciality  1=LOS          2=GrossAmount
'   3=Discount          4=NetAmount    5=Total Collection
'   6=Payer             7=IndvDue      8=CorpDue
'   9=CompanyName
' =====================================================
Function BuildIPBillDict(wsIP As Worksheet, idxIP As Object) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1   ' case-insensitive

    Dim cUHID As Long:      cUHID = ColNum(idxIP, "RegNo")
    Dim cBillNo As Long:    cBillNo = ColNum(idxIP, "InvNo")
    Dim cDocSpec As Long:   cDocSpec = ColNum(idxIP, "DoctorSpeciality")
    Dim cLOS As Long:       cLOS = ColNum(idxIP, "LOS")
    Dim cGross As Long:     cGross = ColNum(idxIP, "GrossAmount")
    Dim cDiscount As Long:  cDiscount = ColNum(idxIP, "Discount")
    Dim cNet As Long:       cNet = ColNum(idxIP, "NetAmount")
    Dim cTotalColl As Long: cTotalColl = ColNum(idxIP, "Total Collection")
    Dim cBillType As Long:  cBillType = ColNum(idxIP, "Payer")
    Dim cIndvDue As Long:   cIndvDue = ColNum(idxIP, "IndvDue")
    Dim cCorpDue As Long:   cCorpDue = ColNum(idxIP, "CorpDue")
    Dim cCompany As Long:   cCompany = ColNum(idxIP, "CompanyName")

    ' Read entire IP Bill sheet into array — one COM call
    Dim lastCol As Long
    lastCol = wsIP.Cells(1, wsIP.Columns.Count).End(xlToLeft).Column
    Dim lastRow As Long
    lastRow = wsIP.Cells(wsIP.Rows.Count, cUHID).End(xlUp).Row
    If lastRow < 2 Then
        Set BuildIPBillDict = dict
        Exit Function
    End If

    Dim ipData As Variant
    ipData = wsIP.Range(wsIP.Cells(1, 1), wsIP.Cells(lastRow, lastCol)).Value

    Dim r As Long, ipKey As String
    For r = 2 To lastRow
        ipKey = Trim(CStr(ipData(r, cUHID))) & "|" & _
                Trim(CStr(ipData(r, cBillNo)))
        If ipKey <> "|" And Not dict.exists(ipKey) Then
            dict(ipKey) = Array( _
                ipData(r, cDocSpec), _
                ipData(r, cLOS), _
                ipData(r, cGross), _
                ipData(r, cDiscount), _
                ipData(r, cNet), _
                ipData(r, cTotalColl), _
                ipData(r, cBillType), _
                ipData(r, cIndvDue), _
                ipData(r, cCorpDue), _
                ipData(r, cCompany))
        End If
    Next r

    Set BuildIPBillDict = dict
End Function


' =====================================================
' MODULE 3 - WRITE IP BILL DATA TO FINALCLEAN ROW
'
' O(1) replacement for the old FillFromIPBill O(n) scan.
' Looks up the pre-built dictIPBill and writes the 9
' fields directly to the FinalClean summary row.
' =====================================================
Sub WriteIPBillToRow(wsF As Worksheet, rowF As Long, _
                     uhid As String, billNo As String, _
                     dictIPBill As Object)
    Dim ipKey As String: ipKey = uhid & "|" & billNo
    If Not dictIPBill.exists(ipKey) Then Exit Sub

    Dim v As Variant: v = dictIPBill(ipKey)
    wsF.Cells(rowF, 25).Value = v(0)   ' Doc Speciality
    ' Col 26 = BedType       (from DSD via UpdateDischargeDetailsFromDSD)
    ' Col 27 = Surgery Level  (from Breakup via Module2_SurgeryBreakup_PRO)
    ' Col 28 = Discharge Bed  (from DSD)
    ' Col 29 = Discharge Ward (from DSD)
    wsF.Cells(rowF, 30).Value = v(1)   ' LOS
    wsF.Cells(rowF, 31).Value = v(2)   ' Gross Amount
    wsF.Cells(rowF, 32).Value = v(3)   ' Discount
    wsF.Cells(rowF, 33).Value = v(4)   ' Net Amount
    wsF.Cells(rowF, 34).Value = v(5)   ' Total Collection
    wsF.Cells(rowF, 35).Value = v(6)   ' Bill Type (Payer)
    wsF.Cells(rowF, 36).Value = v(7)   ' Individual Due
    wsF.Cells(rowF, 37).Value = v(8)   ' Company Due
    wsF.Cells(rowF, 38).Value = v(9)   ' Company Name
End Sub


' =====================================================
' MODULE 3 - UPDATE DISCHARGE DETAILS FROM DSD
'
' Pass 1: DSD rows indexed into dictionary (O(m)).
' Pass 2: Writes to FinalClean orange summary rows.
'
' OPTIMISATION (vs original):
'   Pass 1: DSD sheet read into array once — one COM call
'           replaces 4 per-cell reads per DSD row.
'   Pass 2: Iterates dictDSD.Keys (only as many iterations
'           as distinct bills in DSD) rather than scanning
'           all lastRowF FinalClean rows. Uses BuildSumRowDict
'           to map each key directly to its summary row index
'           — zero Interior.Color reads needed.
' =====================================================
Sub UpdateDischargeDetailsFromDSD(wsF As Worksheet, wsDSD As Worksheet, _
                                   ByVal idxDSD As Object)
    Dim lastRowF As Long, lastRowD As Long, i As Long
    Dim cUHID As Long:    cUHID = ColNum(idxDSD, "UHID")
    Dim cBillNo As Long:  cBillNo = ColNum(idxDSD, "Billno")
    Dim cBedCat As Long:  cBedCat = ColNum(idxDSD, "BillableBedCategory")  ' Col X — feeds FC_BEDTYPE
    Dim cBed As Long:     cBed = ColNum(idxDSD, "DischargeBedName")
    Dim cWard As Long:    cWard = ColNum(idxDSD, "DischargeWardName")

    lastRowF = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row
    lastRowD = wsDSD.Cells(wsDSD.Rows.Count, cUHID).End(xlUp).Row

    ' --- Pass 1: build DSD dictionary ---
    ' Priority per UHID+Billno:
    '   1. First row where ServiceName = "Surgery" or "Surgery Package"
    '   2. Else first row where ServiceName = "Room Rent"
    '   3. Else first row regardless of ServiceName
    '
    ' Three parallel dictionaries track each priority level.
    ' At the end, higher-priority dict wins for each key.
    Dim dsdLastCol As Long
    dsdLastCol = wsDSD.Cells(1, wsDSD.Columns.Count).End(xlToLeft).Column
    Dim dsdArr As Variant
    dsdArr = wsDSD.Range(wsDSD.Cells(1, 1), wsDSD.Cells(lastRowD, dsdLastCol)).Value

    ' Resolve ServiceName column in DSD
    Dim cSvcName As Long: cSvcName = 0
    Dim hc As Long
    For hc = 1 To dsdLastCol
        If Trim(CStr(dsdArr(1, hc))) = "ServiceName" Then cSvcName = hc
    Next hc

    ' dictSurg     : UHID|Billno -> vals where ServiceName = Surgery / Surgery Package (priority 1)
    ' dictRoomRent : UHID|Billno -> vals where ServiceName = Room Rent (priority 2)
    ' dictFirst    : UHID|Billno -> vals first occurrence regardless (priority 3)
    Dim dictSurg     As Object: Set dictSurg = CreateObject("Scripting.Dictionary"): dictSurg.CompareMode = 1
    Dim dictRoomRent As Object: Set dictRoomRent = CreateObject("Scripting.Dictionary"): dictRoomRent.CompareMode = 1
    Dim dictFirst    As Object: Set dictFirst = CreateObject("Scripting.Dictionary"): dictFirst.CompareMode = 1

    Dim dictDSD As Object
    Set dictDSD = CreateObject("Scripting.Dictionary")
    dictDSD.CompareMode = 1

    Dim dsdKey As String
    Dim svcUC  As String
    For i = 2 To lastRowD
        dsdKey = Trim(CStr(dsdArr(i, cUHID))) & "|" & _
                 Trim(CStr(dsdArr(i, cBillNo)))
        If dsdKey = "|" Then GoTo NextDSDRow

        Dim dsdValsArr As Variant
        dsdValsArr = Array( _
            dsdArr(i, cBedCat), _
            dsdArr(i, cBed), _
            dsdArr(i, cWard))

        ' Priority 3: first occurrence of any row
        If Not dictFirst.exists(dsdKey) Then dictFirst(dsdKey) = dsdValsArr

        ' Priority 1 & 2: check ServiceName
        If cSvcName > 0 Then
            svcUC = Trim(UCase(CStr(dsdArr(i, cSvcName))))
            If svcUC = "SURGERY" Or svcUC = SVC_SURGERY_PACKAGE Then
                ' Priority 1 — first Surgery or Surgery Package row
                If Not dictSurg.exists(dsdKey) Then dictSurg(dsdKey) = dsdValsArr
            ElseIf svcUC = SVC_ROOM_RENT Then
                ' Priority 2 — first Room Rent row
                If Not dictRoomRent.exists(dsdKey) Then dictRoomRent(dsdKey) = dsdValsArr
            End If
        End If
NextDSDRow:
    Next i

    ' Merge into final dictDSD: priority 1 wins, then 2, then 3
    Dim allKeys As Object: Set allKeys = CreateObject("Scripting.Dictionary"): allKeys.CompareMode = 1
    Dim k As Variant
    For Each k In dictSurg.Keys:     allKeys(CStr(k)) = True: Next k
    For Each k In dictRoomRent.Keys: allKeys(CStr(k)) = True: Next k
    For Each k In dictFirst.Keys:    allKeys(CStr(k)) = True: Next k

    For Each k In allKeys.Keys
        Dim kStr As String: kStr = CStr(k)
        If dictSurg.exists(kStr) Then
            dictDSD(kStr) = dictSurg(kStr)
        ElseIf dictRoomRent.exists(kStr) Then
            dictDSD(kStr) = dictRoomRent(kStr)
        Else
            dictDSD(kStr) = dictFirst(kStr)
        End If
    Next k

    If dictDSD.Count = 0 Then Exit Sub

    ' --- Pass 2: write to FinalClean orange summary rows ---
    ' Read FinalClean cols 1 through FC_SVCNAME into array, then build summary row
    ' dict (UHID|BillNo -> row index). Iterate dictDSD.Keys —
    ' only as many iterations as bills in DSD, not all lastRowF rows.
    Dim fcArr As Variant
    fcArr = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_SVCNAME)).Value

    Dim dictSumRows As Object
    Set dictSumRows = BuildSumRowDict(fcArr, lastRowF)

    Dim bk As Variant
    For Each bk In dictDSD.Keys
        dsdKey = CStr(bk)
        If dictSumRows.exists(dsdKey) Then
            Dim rowF As Long:       rowF = CLng(dictSumRows(dsdKey))
            Dim dsdVals As Variant: dsdVals = dictDSD(dsdKey)
            wsF.Cells(rowF, FC_BEDTYPE).Value = dsdVals(0)     ' BedType
            wsF.Cells(rowF, FC_DISCHBED).Value = dsdVals(1)    ' Discharge Bed
            wsF.Cells(rowF, FC_DISCHWARD).Value = dsdVals(2)   ' Discharge Ward
        End If
    Next bk
End Sub


' =====================================================
' MODULE 3 - FORMATTING
' =====================================================
Sub ApplyFullGrid(ws As Worksheet)
    Dim lastRow As Long, lastCol As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    With ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Borders
        .LineStyle = xlContinuous: .Color = CLR_GRID: .Weight = xlThin
    End With
End Sub

Sub ExtendSummaryFormatting(ws As Worksheet)
    Dim lastRow As Long, lastCol As Long, i As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For i = 2 To lastRow
        If ws.Cells(i, 1).Interior.Color = CLR_SUMMARY Then
            With ws.Range(ws.Cells(i, 12), ws.Cells(i, lastCol))
                .Interior.Color = CLR_SUMMARY: .Font.Bold = True
            End With
        End If
    Next i
End Sub

' =====================================================
' MODULE 3 - FILL SURGERY NAMES INTO SUMMARY ROWS
'
' For each orange summary row in FinalClean, scans the
' bill group for any SurgeonFee Net rows and collects
' the ItemName (surgery name) from each.
' Writes the comma-joined list into col I of the
' summary row, e.g. "Appendectomy, Lap Chole".
' If no SurgeonFee Net rows exist, col I stays blank.
'
' OPTIMISATION: cols 1, 7, 9 read into array once.
' Summary row detection uses blank ServiceName sentinel —
' zero Interior.Color reads in either loop.
' =====================================================
Sub FillSurgerySummaryNames(ws As Worksheet)

    Dim lastRow As Long: lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ' Read cols 1 (UHID), 7 (ServiceName), 9 (ItemName) — one COM call
    Dim arr As Variant
    arr = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, FC_ITEMNAME)).Value

    Dim i        As Long
    Dim grpStart As Long: grpStart = 2

    For i = 2 To lastRow
        ' Summary row sentinel: ServiceName (col 7) blank, UHID (col 1) present
        If Trim(CStr(arr(i, FC_SVCNAME))) = "" And Trim(CStr(arr(i, FC_UHID))) <> "" Then

            Dim surgNames As String: surgNames = ""
            Dim r As Long
            For r = grpStart To i - 1
                ' Data rows have non-blank ServiceName
                If Trim(CStr(arr(r, FC_SVCNAME))) <> "" Then
                    Dim rSvc As String
                    rSvc = Trim(UCase(CStr(arr(r, FC_SVCNAME))))
                    If rSvc = SVC_SURGEONFEE Or rSvc = SVC_SURGERY_PACKAGE Then
                        Dim sName As String
                        sName = Trim(CStr(arr(r, FC_ITEMNAME)))
                        If sName <> "" Then
                            If surgNames = "" Then
                                surgNames = sName
                            ElseIf InStr(1, surgNames, sName, vbTextCompare) = 0 Then
                                surgNames = surgNames & ", " & sName
                            End If
                        End If
                    End If
                End If
            Next r

            If surgNames <> "" Then
                ws.Cells(i, FC_ITEMNAME).Value = surgNames
                ws.Cells(i, FC_ITEMNAME).Font.Bold = True
                ws.Cells(i, FC_ITEMNAME).Interior.Color = CLR_SUMMARY
            End If

            grpStart = i + 1
        End If
    Next i

End Sub


Sub FormatFinalCleanHeaders(ws As Worksheet)
    Dim lastCol As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        .Font.Bold = True: .Font.Size = 13
        .Interior.Color = CLR_ROW_HDR
        .HorizontalAlignment = xlCenter
    End With
    ws.Columns.AutoFit
End Sub


' =====================================================
' BREAKUP DISCOUNT CHECK & APPLICATION
' Called automatically after Breakup sheet is uploaded.
'
' Refactored: column positions are resolved via
' BuildColIndex/ColNum against the Breakup sheet header
' row instead of hardcoded numbers, so this sub remains
' correct if the Breakup sheet structure changes.
'
' Discount logic (updated):
'   DiscountPercent is NOT read from col T directly.
'   Instead, discPct is calculated per row as:
'     discPct = (DiscountAmount [col U] / SurgeryAmountGross [col S]) * 100
'   This is used only when DiscountAmount > 0 AND
'   SurgeryAmountGross > 0 (guards against div-by-zero).
'   discFactor = 1 - (discPct / 100)
'   Applied to: SurgeonFee Net, Anesthesia Net,
'               OTCharges Net, OTGasCharges Net,
'               AsstSurgeonCharges Net
' =====================================================
Sub ApplyBreakupDiscount()

    Dim wsB As Worksheet
    On Error Resume Next
    Set wsB = ThisWorkbook.Sheets("Breakup")
    On Error GoTo 0

    If wsB Is Nothing Then Exit Sub

    Dim lastRow As Long
    lastRow = wsB.Cells(wsB.Rows.Count, 1).End(xlUp).Row
    If lastRow < 2 Then Exit Sub

    ' Resolve column positions from header row
    Dim idxB As Object: Set idxB = BuildColIndex(wsB)

    Dim colS  As Long: colS = ColNum(idxB, "SurgeryAmount Gross")    ' col S — denominator for discPct
    Dim colU  As Long: colU = ColNum(idxB, "DiscountAmount")         ' col U — numerator for discPct
    Dim colZ  As Long                                                 ' TotalAmount — validation only
    On Error Resume Next: colZ = ColNum(idxB, "TotalAmount"): On Error GoTo 0
    Dim colBC As Long: colBC = ColNum(idxB, "SurgeonFee Net")
    Dim colBD As Long: colBD = ColNum(idxB, "Anesthesia Net")
    Dim colBF As Long: colBF = ColNum(idxB, "OTCharges Net")
    Dim colBG As Long: colBG = ColNum(idxB, "OTGasCharges Net")
    Dim colBH As Long: colBH = ColNum(idxB, "AsstSurgeonCharges Net")

    ' Verify required columns found (colZ optional — only used for sanity check)
    If colS = 0 Or colU = 0 Or colBC = 0 Or colBD = 0 Or colBF = 0 Or colBG = 0 Or colBH = 0 Then
        MsgBox "ApplyBreakupDiscount: one or more required columns not found in Breakup sheet." & _
               vbNewLine & "Expected: SurgeryAmount Gross, DiscountAmount, SurgeonFee Net, " & _
               "Anesthesia Net, OTCharges Net, OTGasCharges Net, AsstSurgeonCharges Net." & _
               vbNewLine & "Check header row spelling.", vbExclamation, "Breakup Discount"
        Exit Sub
    End If

    ' Find first row where DiscountAmount > 0 (used for sanity check only)
    Dim firstDiscRow As Long: firstDiscRow = 0
    Dim r As Long
    For r = 2 To lastRow
        If IsNumeric(wsB.Cells(r, colU).Value) Then
            If CDbl(wsB.Cells(r, colU).Value) > 0 Then
                firstDiscRow = r
                Exit For
            End If
        End If
    Next r

    If firstDiscRow = 0 Then Exit Sub

    ' Sanity check: TotalAmount (colZ) should equal OTCharges Net (colBF) on first discount row
    Dim zVal  As Double: zVal = 0
    If colZ > 0 Then zVal = val(wsB.Cells(firstDiscRow, colZ).Value)
    Dim bfVal As Double: bfVal = val(wsB.Cells(firstDiscRow, colBF).Value)
    If colZ > 0 And Abs(zVal - bfVal) > 0.01 Then Exit Sub

    Dim discPct    As Double
    Dim discFactor As Double
    Dim grossAmt   As Double
    Dim discAmt    As Double
    Dim applyTo    As Variant
    applyTo = Array(colBC, colBD, colBF, colBG, colBH)

    Dim col     As Variant
    Dim cellVal As Double

    For r = 2 To lastRow
        ' Read DiscountAmount (col U) and SurgeryAmountGross (col S)
        If IsNumeric(wsB.Cells(r, colU).Value) And IsNumeric(wsB.Cells(r, colS).Value) Then
            discAmt = CDbl(wsB.Cells(r, colU).Value)
            grossAmt = CDbl(wsB.Cells(r, colS).Value)

            ' Only proceed if both are positive (guards div-by-zero and blank rows)
            If discAmt > 0 And grossAmt > 0 Then
                discPct = (discAmt / grossAmt) * 100
                discFactor = 1 - (discPct / 100)

                For Each col In applyTo
                    If IsNumeric(wsB.Cells(r, col).Value) Then
                        cellVal = CDbl(wsB.Cells(r, col).Value)
                        If cellVal <> 0 And cellVal <> 1 Then
                            wsB.Cells(r, col).Value = Round(cellVal * discFactor, 0)
                        End If
                    End If
                Next col
            End If
        End If
    Next r

    MsgBox "Breakup discount applied successfully.", vbInformation, "Breakup Discount"

End Sub
