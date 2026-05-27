Attribute VB_Name = "SharedUtils"
Option Explicit

' =====================================================
' MODULE-LEVEL CONSTANTS
' Public so CoreProcessing and PayoutsAndUI can share them.
'
' NOTE: Colour constants (CLR_*) and payout rule constants
' (RULE_*, SVC_*, ITEM_*, BCLASS_*, etc.) now live in
' RulesConfig.bas.  The FC_* column constants below are
' structural, not business rules, so they remain here.
' =====================================================

' FinalClean source columns (cols 1-12)
Public Const FC_UHID       As Long = 1
Public Const FC_PATNAME    As Long = 2
Public Const FC_IPNO       As Long = 3   ' IPNo from DSD — inserted col C
Public Const FC_BILLNO     As Long = 4
Public Const FC_DISCHARGE  As Long = 6
Public Const FC_SUBDEPT    As Long = 7
Public Const FC_SVCNAME    As Long = 8
Public Const FC_PERFDOC    As Long = 9
Public Const FC_ITEMNAME   As Long = 10
Public Const FC_ADMDOC     As Long = 11
Public Const FC_NETAMT     As Long = 12

' FinalClean analytics columns (cols 13-38)
Public Const FC_ADMIN_CHARGES As Long = 23  ' Admin Charges (Borse)
Public Const FC_BEDTYPE    As Long = 26
Public Const FC_SURGERYLEVEL As Long = 27
Public Const FC_DISCHBED   As Long = 28
Public Const FC_DISCHWARD  As Long = 29
Public Const FC_LOS        As Long = 30
Public Const FC_BILLTYPE   As Long = 35
Public Const FC_COMP       As Long = 38

' =====================================================
' MODULE 1 - SHARED UTILITIES
' SharedUtils.bas
'
' Contains all shared helper functions used across
' CoreProcessing and PayoutsAndUI modules.
' No dependencies on other modules.
' =====================================================


' =====================================================
' SHARED UTILITY: BUILD COLUMN INDEX FROM HEADER ROW
' =====================================================
Function BuildColIndex(ByVal ws As Worksheet) As Object
    Dim dict As Object
    Dim lastCol As Long, i As Long
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For i = 1 To lastCol
        Dim h As String
        h = Trim(ws.Cells(1, i).Value)
        If h <> "" And Not dict.exists(h) Then dict(h) = i
    Next i
    Set BuildColIndex = dict
End Function


' =====================================================
' SHARED UTILITY: SAFE COLUMN LOOKUP
' =====================================================
Function ColNum(ByVal dict As Object, ByVal headerName As String) As Long
    If dict.exists(headerName) Then
        ColNum = dict(headerName)
    Else
        ColNum = 0
        Err.Raise vbObjectError + 999, "ColNum", _
            "Header not found: [" & headerName & "]" & vbNewLine & _
            "Check spelling and spacing in the sheet Row 1."
    End If
End Function


' =====================================================
' SHARED UTILITY: STRIP NAME PREFIXES
' Strips "Dr." or "Dr " prefix from a name
' =====================================================
Function StripNamePrefix(ByVal name As String) As String
    Dim s As String
    s = Trim(name)
    If Left(UCase(s), 3) = "DR." Then
        s = Trim(Mid(s, 4))
    ElseIf Left(UCase(s), 3) = "DR " Then
        s = Trim(Mid(s, 3))
    End If
    StripNamePrefix = s
End Function


' =====================================================
' SHARED UTILITY: CLASSIFY ALL BILLS IN FINALCLEAN
' Returns a dictionary: key = UHID|BillNo
'   value = classification string:
'     "IVF" -> IVF Bills (any row in bill has SubDepartmentName = IVF)
'     "ED"  -> ED Bills (BillNo starts with EWDI)
'     "SP"  -> Surgeon Payouts (SurgeonFee Net non-zero, no non-zero Pkg)
'     "PP"  -> Package Payouts (Surgery Package non-zero)
'     "HMP" -> Hospital Package & MTP
'     "PH"  -> Physician Payouts (everything else)
'
' IVF takes highest priority — IVF bills are excluded from all
' other payout sheets (Casualty, Surgeon, Package, Physician).
'
' Also populates dictSurgFeeNonZero and dictPkgNonZero
' for callers that need them.
'
' OPTIMISATION (vs original):
'   - Sheet read into Variant array in one COM call at the top.
'     All subsequent reads are array accesses (no COM overhead).
'   - Pass B (O(n×m) inner loop for SurgFeeNonZero) eliminated.
'     Non-zero surgical fee rows are flagged inside the single
'     Pass A loop, reducing complexity from O(n + k×n) to O(n).
'   - The third full-sheet scan that built allBills is removed;
'     allBills is populated as a side-effect of Pass A.
' =====================================================
Function ClassifyAllBills(wsF As Worksheet, _
                           lastRowF As Long, _
                           dictSurgFeeNonZero As Object, _
                           dictPkgNonZero As Object) As Object

    ' --- Read entire FinalClean into array: one COM call ---
    Dim arr As Variant
    arr = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, 12)).Value

    Dim fUHID    As Long: fUHID = FC_UHID        ' 1
    Dim fBillNo  As Long: fBillNo = FC_BILLNO    ' 3
    Dim fSubDept As Long: fSubDept = FC_SUBDEPT  ' 6
    Dim fSvcName As Long: fSvcName = FC_SVCNAME  ' 7
    Dim fItemName As Long: fItemName = FC_ITEMNAME ' 9
    Dim fNetAmt  As Long: fNetAmt = FC_NETAMT    ' 11

    Dim dictHasSurgFee As Object
    Dim dictHasPkg     As Object
    Dim dictHMPNonZero As Object
    Dim dictHasIVF     As Object
    Dim allBills       As Object
    Set dictHasSurgFee = CreateObject("Scripting.Dictionary"): dictHasSurgFee.CompareMode = 1
    Set dictHasPkg = CreateObject("Scripting.Dictionary"): dictHasPkg.CompareMode = 1
    Set dictHMPNonZero = CreateObject("Scripting.Dictionary"): dictHMPNonZero.CompareMode = 1
    Set dictHasIVF = CreateObject("Scripting.Dictionary"): dictHasIVF.CompareMode = 1
    Set allBills = CreateObject("Scripting.Dictionary"): allBills.CompareMode = 1

    Dim i As Long, cK As String, csvc As String, cAmt As Double, citem As String

    ' Single O(n) pass — replaces old Pass A + Pass B + allBills scan
    For i = 2 To lastRowF
        cK = Trim(CStr(arr(i, fUHID))) & "|" & Trim(CStr(arr(i, fBillNo)))
        If cK = "|" Then GoTo NextCA

        ' Track every unique bill key (replaces the old third full-sheet pass)
        If Not allBills.exists(cK) Then allBills(cK) = True

        csvc = Trim(UCase(CStr(arr(i, fSvcName))))
        citem = Trim(UCase(CStr(arr(i, fItemName))))
        cAmt = val(arr(i, fNetAmt))

        ' IVF sub-department flag
        If Trim(UCase(CStr(arr(i, fSubDept)))) = SUBDEPT_IVF Then
            If Not dictHasIVF.exists(cK) Then dictHasIVF(cK) = True
        End If

        Select Case csvc
            Case SVC_SURGEONFEE
                If Not dictHasSurgFee.exists(cK) Then dictHasSurgFee(cK) = True
                ' Non-zero SurgeonFee -> flag immediately (eliminates old Pass B)
                If cAmt <> 0 Then
                    If Not dictSurgFeeNonZero.exists(cK) Then dictSurgFeeNonZero(cK) = True
                End If
            Case SVC_ANESTHESIA, SVC_OTCHARGES, SVC_ASST_SURGEON
                ' These surgical fee components also qualify the bill for SP
                If cAmt <> 0 And dictHasSurgFee.exists(cK) Then
                    If Not dictSurgFeeNonZero.exists(cK) Then dictSurgFeeNonZero(cK) = True
                End If
            Case SVC_SURGERY_PACKAGE
                If Not dictHasPkg.exists(cK) Then dictHasPkg(cK) = True
                If cAmt <> 0 Then
                    If Not dictPkgNonZero.exists(cK) Then dictPkgNonZero(cK) = True
                End If
        End Select

        If (citem = ITEM_MTP Or citem = ITEM_HOSPITAL_PKG) And cAmt <> 0 Then
            If Not dictHMPNonZero.exists(cK) Then dictHMPNonZero(cK) = True
        End If

NextCA:
    Next i

    ' Second pass over anesthesia/OT/asst rows whose SurgeonFee flag
    ' arrived later in the sheet than those rows.
    ' (Handles edge case: bill has ANA/OT row before its SURGEONFEE row.)
    For i = 2 To lastRowF
        cK = Trim(CStr(arr(i, fUHID))) & "|" & Trim(CStr(arr(i, fBillNo)))
        If cK = "|" Then GoTo NextCB
        If Not dictHasSurgFee.exists(cK) Then GoTo NextCB
        If dictSurgFeeNonZero.exists(cK) Then GoTo NextCB   ' already flagged
        csvc = Trim(UCase(CStr(arr(i, fSvcName))))
        cAmt = val(arr(i, fNetAmt))
        Select Case csvc
            Case SVC_ANESTHESIA, SVC_OTCHARGES, SVC_ASST_SURGEON
                If cAmt <> 0 Then dictSurgFeeNonZero(cK) = True
        End Select
NextCB:
    Next i

    ' Build final classification dict from allBills
    Dim dictClass As Object
    Set dictClass = CreateObject("Scripting.Dictionary"): dictClass.CompareMode = 1

    Dim bk As Variant
    For Each bk In allBills.Keys
        Dim bks As String: bks = CStr(bk)
        Dim edParts As Variant: edParts = Split(bks, "|")
        If dictHasIVF.exists(bks) Then
            dictClass(bks) = BCLASS_IVF
        ElseIf UCase(Left(Trim(CStr(edParts(1))), Len(BILLNO_ED_PREFIX))) = BILLNO_ED_PREFIX Then
            dictClass(bks) = BCLASS_ED
        ElseIf dictPkgNonZero.exists(bks) Then
            dictClass(bks) = BCLASS_PP
        ElseIf dictSurgFeeNonZero.exists(bks) Then
            dictClass(bks) = BCLASS_SP
        ElseIf dictHMPNonZero.exists(bks) Then
            dictClass(bks) = BCLASS_HMP
        Else
            dictClass(bks) = BCLASS_PH
        End If
    Next bk

    Set ClassifyAllBills = dictClass
End Function


' =====================================================
' SHARED UTILITY: COMPUTE BILL-LEVEL AMOUNTS
' Used by both Surgeon Payouts and Package Payouts.
' Returns an 8-element array:
'   0=ConsultPayout, 1=ConsultSVH,
'   2=ProcedureCharges, 3=AllElse,
'   4=Radiology, 5=Lab, 6=Pharmacy, 7=NetAmount
'
' OPTIMISATION (vs original):
'   - Accepts pre-read fcData Variant array and dictSumRows
'     dictionary instead of wsF + lastRowF.
'   - Zero COM calls — all reads are array / dictionary
'     accesses.  The old version did lastRowF COM reads per
'     bill; with 300 bills that was 300 × n reads total.
'   - allElseServices array is built once by the caller and
'     passed in, avoiding repeated GetAllElseServices() calls.
'
' CALLER RESPONSIBILITIES:
'   fcData      = wsF.Range(...).Value (cols 1-35, rows 1-lastRowF)
'   dictSumRows = dict keyed "UHID|BillNo" -> row index of the
'                 orange summary row for that bill.
'                 Build once with BuildSumRowDict(fcData, lastRowF).
'   allElseSvcs = GetAllElseServices() called once by the caller.
' =====================================================
Function ComputeBillAmounts(fcData As Variant, _
                             dictSumRows As Object, _
                             allElseSvcs As Variant, _
                             bkUHID As String, bkBill As String) As Variant

    Dim consultTotal As Double: consultTotal = 0
    Dim procTotal    As Double: procTotal = 0
    Dim allElseTotal As Double: allElseTotal = 0
    Dim admDoc       As String: admDoc = ""
    Dim radAmt       As Double: radAmt = 0
    Dim labAmt       As Double: labAmt = 0
    Dim pharAmt      As Double: pharAmt = 0
    Dim netAmt       As Double: netAmt = 0

    ' Read analytics columns from the orange summary row directly —
    ' one dictionary lookup + a few array reads instead of scanning all rows.
    Dim bkKey As String: bkKey = bkUHID & "|" & bkBill
    If dictSumRows.exists(bkKey) Then
        Dim sr As Long: sr = CLng(dictSumRows(bkKey))
        radAmt = val(fcData(sr, 18))    ' Radiology Services total
        labAmt = val(fcData(sr, 19))    ' Laboratory Services total
        pharAmt = val(fcData(sr, 16))   ' Pharmacy total
        netAmt = val(fcData(sr, 11))    ' Net Amount total
    End If

    Dim m As Long
    Dim lastRow As Long: lastRow = UBound(fcData, 1)

    For m = 2 To lastRow
        If Trim(CStr(fcData(m, FC_UHID))) <> bkUHID Then GoTo NextCBA
        If Trim(CStr(fcData(m, FC_BILLNO))) <> bkBill Then GoTo NextCBA

        Dim rowSvc  As String: rowSvc = Trim(UCase(CStr(fcData(m, FC_SVCNAME))))
        Dim rowItem As String: rowItem = Trim(UCase(CStr(fcData(m, FC_ITEMNAME))))
        Dim rowAmt  As Double: rowAmt = val(fcData(m, FC_NETAMT))

        ' Skip orange summary rows (ServiceName is blank on them)
        If rowSvc = "" Then GoTo NextCBA

        ' Capture admDoc from the first non-summary row of this bill
        If admDoc = "" Then admDoc = Trim(CStr(fcData(m, FC_ADMDOC)))

        If rowSvc = SVC_CONSULTATIONS Then
            Dim stripped As String
            stripped = UCase(StripNamePrefix(Trim(CStr(fcData(m, FC_ITEMNAME)))))
            If stripped = UCase(admDoc) Then consultTotal = consultTotal + rowAmt
        End If

        If rowSvc = SVC_PROCEDURE_CHARGES And rowItem <> ITEM_MTP Then
            procTotal = procTotal + rowAmt
        End If

        If rowSvc <> SVC_OTCHARGES Then
            Dim isPharmacyOther As Boolean
            isPharmacyOther = (rowSvc = SVC_OTHER_CHARGES) And _
                              (rowItem = ITEM_PHARMACY_CHARGES Or rowItem = ITEM_PHARMACY)
            If Not isPharmacyOther Then
                Dim ae As Variant
                For Each ae In allElseSvcs
                    If rowSvc = UCase(CStr(ae)) Then
                        allElseTotal = allElseTotal + rowAmt
                        Exit For
                    End If
                Next ae
            End If
        End If

NextCBA:
    Next m

    Dim result(7) As Variant
    result(0) = Round(consultTotal * GetCurrentConsultDocPct(), 0)
    result(1) = Round(consultTotal * GetCurrentConsultSvhPct(), 0)
    result(2) = Round(procTotal, 0)
    result(3) = Round(allElseTotal, 0)
    result(4) = Round(radAmt, 0)
    result(5) = Round(labAmt, 0)
    result(6) = Round(pharAmt, 0)
    result(7) = Round(netAmt, 0)

    ComputeBillAmounts = result
End Function


' =====================================================
' SHARED UTILITY: BUILD SUMMARY ROW DICTIONARY
' Returns a dict: key = "UHID|BillNo" -> row index (Long)
' of the orange summary row for that bill in FinalClean.
'
' Call once before any loop that calls ComputeBillAmounts,
' then pass the result into each ComputeBillAmounts call.
'
' Uses the fcData Variant array (not the sheet) so there
' are zero COM reads after the initial array load.
' =====================================================
Function BuildSumRowDict(fcData As Variant, lastRowF As Long) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary"): dict.CompareMode = 1

    Dim i As Long
    For i = 2 To lastRowF
        ' Summary rows have empty ServiceName (col 7)
        If Trim(CStr(fcData(i, FC_SVCNAME))) = "" Then
            Dim sk As String
            sk = Trim(CStr(fcData(i, FC_UHID))) & "|" & _
                 Trim(CStr(fcData(i, FC_BILLNO)))
            If sk <> "|" And Not dict.exists(sk) Then dict(sk) = i
        End If
    Next i

    Set BuildSumRowDict = dict
End Function


' =====================================================
' SHARED UTILITY: BUILD IP BILL DISCOUNT DICTIONARY
'
' Returns a dict keyed "RegNo|InvNo" -> Discount value.
' Returns an empty (but valid) dictionary if the IP Bill
' sheet is absent or has no data rows, so callers can
' always do a safe .exists() check without extra guards.
'
' Replaces five identical copy-pasted blocks that previously
' appeared in CreateBuiltupSurgeons, CreateBuiltupAsstSurgeons,
' CreateBuiltupConsultations, CreateBuiltupProcedures, and
' CreateBuiltupAnaesthetists.
' =====================================================
Function BuildIPDiscountDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1   ' case-insensitive

    Dim wsIP As Worksheet
    On Error Resume Next
    Set wsIP = ThisWorkbook.Sheets("IP Bill")
    On Error GoTo 0
    If wsIP Is Nothing Then
        Set BuildIPDiscountDict = dict
        Exit Function
    End If

    Dim idxIP  As Object:  Set idxIP = BuildColIndex(wsIP)
    Dim cRegNo As Long:    cRegNo = ColNum(idxIP, "RegNo")
    Dim cInvNo As Long:    cInvNo = ColNum(idxIP, "InvNo")
    Dim cDisc  As Long:    cDisc = ColNum(idxIP, "Discount")

    If cRegNo = 0 Or cInvNo = 0 Or cDisc = 0 Then
        Set BuildIPDiscountDict = dict
        Exit Function
    End If

    Dim lastRow As Long: lastRow = wsIP.Cells(wsIP.Rows.Count, cRegNo).End(xlUp).Row
    If lastRow < 2 Then
        Set BuildIPDiscountDict = dict
        Exit Function
    End If

    Dim lastCol As Long: lastCol = wsIP.Cells(1, wsIP.Columns.Count).End(xlToLeft).Column
    Dim arr As Variant
    arr = wsIP.Range(wsIP.Cells(1, 1), wsIP.Cells(lastRow, lastCol)).Value

    Dim r As Long, k As String
    For r = 2 To lastRow
        k = Trim(CStr(arr(r, cRegNo))) & "|" & Trim(CStr(arr(r, cInvNo)))
        If k <> "|" And Not dict.exists(k) Then dict(k) = arr(r, cDisc)
    Next r

    Set BuildIPDiscountDict = dict
End Function


' =====================================================
' SHARED UTILITY: BUILD IP BILL GROSS AMOUNT DICTIONARY
'
' Returns a dict keyed "RegNo|InvNo" -> GrossAmount value.
' Returns an empty (but valid) dictionary if the IP Bill
' sheet is absent or has no data rows.
'
' Replaces five identical copy-pasted blocks that previously
' appeared in CreateBuiltupSurgeons, CreateBuiltupAsstSurgeons,
' CreateBuiltupConsultations, CreateBuiltupProcedures, and
' CreateBuiltupAnaesthetists.
' =====================================================
Function BuildIPGrossDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1   ' case-insensitive

    Dim wsIP As Worksheet
    On Error Resume Next
    Set wsIP = ThisWorkbook.Sheets("IP Bill")
    On Error GoTo 0
    If wsIP Is Nothing Then
        Set BuildIPGrossDict = dict
        Exit Function
    End If

    Dim idxIP   As Object: Set idxIP = BuildColIndex(wsIP)
    Dim cRegNo  As Long:   cRegNo = ColNum(idxIP, "RegNo")
    Dim cInvNo  As Long:   cInvNo = ColNum(idxIP, "InvNo")
    Dim cGross  As Long:   cGross = ColNum(idxIP, "GrossAmount")

    If cRegNo = 0 Or cInvNo = 0 Or cGross = 0 Then
        Set BuildIPGrossDict = dict
        Exit Function
    End If

    Dim lastRow As Long: lastRow = wsIP.Cells(wsIP.Rows.Count, cRegNo).End(xlUp).Row
    If lastRow < 2 Then
        Set BuildIPGrossDict = dict
        Exit Function
    End If

    Dim lastCol As Long: lastCol = wsIP.Cells(1, wsIP.Columns.Count).End(xlToLeft).Column
    Dim arr As Variant
    arr = wsIP.Range(wsIP.Cells(1, 1), wsIP.Cells(lastRow, lastCol)).Value

    Dim r As Long, k As String
    For r = 2 To lastRow
        k = Trim(CStr(arr(r, cRegNo))) & "|" & Trim(CStr(arr(r, cInvNo)))
        If k <> "|" And Not dict.exists(k) Then dict(k) = arr(r, cGross)
    Next r

    Set BuildIPGrossDict = dict
End Function

Function BuildIPNetAmountDict() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1   ' case-insensitive

    Dim wsIP As Worksheet
    On Error Resume Next
    Set wsIP = ThisWorkbook.Sheets("IP Bill")
    On Error GoTo 0
    If wsIP Is Nothing Then
        Set BuildIPNetAmountDict = dict
        Exit Function
    End If

    Dim idxIP  As Object: Set idxIP = BuildColIndex(wsIP)
    Dim cRegNo As Long:   cRegNo = ColNum(idxIP, "RegNo")
    Dim cInvNo As Long:   cInvNo = ColNum(idxIP, "InvNo")
    Dim cNet   As Long:   cNet = ColNum(idxIP, "NetAmount")

    If cRegNo = 0 Or cInvNo = 0 Or cNet = 0 Then
        Set BuildIPNetAmountDict = dict
        Exit Function
    End If

    Dim lastRow As Long: lastRow = wsIP.Cells(wsIP.Rows.Count, cRegNo).End(xlUp).Row
    If lastRow < 2 Then
        Set BuildIPNetAmountDict = dict
        Exit Function
    End If

    Dim lastCol As Long: lastCol = wsIP.Cells(1, wsIP.Columns.Count).End(xlToLeft).Column
    Dim arr As Variant
    arr = wsIP.Range(wsIP.Cells(1, 1), wsIP.Cells(lastRow, lastCol)).Value

    Dim r As Long, k As String
    For r = 2 To lastRow
        k = Trim(CStr(arr(r, cRegNo))) & "|" & Trim(CStr(arr(r, cInvNo)))
        If k <> "|" And Not dict.exists(k) Then dict(k) = arr(r, cNet)
    Next r

    Set BuildIPNetAmountDict = dict
End Function


' =====================================================
' SHARED UTILITY: FIND ORANGE SUMMARY ROW NUMBER
'
' DEPRECATED — do not call this from new code.
' It performs an O(n) linear scan per call; for any loop
' that needs multiple lookups use BuildSumRowDict instead,
' which indexes all summary rows in one O(n) pass and
' gives O(1) per-bill lookups.
'
' Marked Private so the VBE Object Browser no longer
' surfaces it as an available entry point, making it
' impossible to accidentally call from other modules.
' =====================================================
Private Function FindSummaryRow(wsF As Worksheet, lastRowF As Long, _
                         uhid As String, billNo As String) As Long
    Dim r As Long
    For r = 2 To lastRowF
        If wsF.Cells(r, 1).Interior.Color = CLR_SUMMARY Then
            If Trim(CStr(wsF.Cells(r, 1).Value)) = uhid And _
               Trim(CStr(wsF.Cells(r, 3).Value)) = billNo Then
                FindSummaryRow = r
                Exit Function
            End If
        End If
    Next r
    FindSummaryRow = 0
End Function


' =====================================================
' SHARED UTILITY: EXTRACT FIRST WORD FROM A STRING
' "MEDIASSIST INDIA PVT LTD - TPA SVWH" -> "MEDIASSIST"
' "TATA AIG GENERAL INSURANCE CO. LTD.- SVWH" -> "TATA"
' Blank / whitespace-only input returns ""
'
' Moved here from PayoutsAndUI so WritePP27Rows (which
' lives in SharedUtils) has no cross-module dependency.
' =====================================================
Function FirstWord(ByVal s As String) As String
    Dim t As String: t = Trim(s)
    If t = "" Then FirstWord = "": Exit Function
    Dim spacePos As Long: spacePos = InStr(t, " ")
    If spacePos > 0 Then
        FirstWord = Left(t, spacePos - 1)
    Else
        FirstWord = t   ' Single-word string — return as-is
    End If
End Function


' =====================================================
' SHARED UTILITY: WRITE PAYOUT SECTION HEADER
' =====================================================
Sub WritePayoutSectionHeader(ws As Worksheet, ByRef writeRow As Long, _
                              title As String, numCols As Long)
    With ws.Cells(writeRow, 1)
        .Value = title
        .Font.Bold = True: .Font.Size = 14
        .Interior.Color = CLR_SEC_HDR
        .Font.Color = RGB(255, 255, 255)
    End With
    ws.Range(ws.Cells(writeRow, 1), ws.Cells(writeRow, numCols)).Merge
    ws.Rows(writeRow).rowHeight = 25
    writeRow = writeRow + 1
End Sub


' =====================================================
' SHARED UTILITY: WRITE COLUMN HEADER ROW
' =====================================================
Sub WriteColHeaders(ws As Worksheet, ByRef writeRow As Long, headers As Variant)
    Dim j As Long
    For j = 0 To UBound(headers)
        With ws.Cells(writeRow, j + 1)
            .Value = headers(j): .Font.Bold = True
            .Interior.Color = CLR_ROW_HDR
            .HorizontalAlignment = xlCenter: .Font.Size = 11
        End With
    Next j
    writeRow = writeRow + 1
End Sub


' =====================================================
' SHARED UTILITY: APPLY BORDERS TO RANGE
' =====================================================
Sub ApplyBorders(ws As Worksheet, firstRow As Long, lastRow As Long, numCols As Long)
    With ws.Range(ws.Cells(firstRow, 1), ws.Cells(lastRow, numCols)).Borders
        .LineStyle = xlContinuous
        .Color = CLR_GRID
        .Weight = xlThin
    End With
End Sub


' =====================================================
' SHARED UTILITY: APPLY THICK OUTSIDE BORDER TO COLUMN RANGE
' Draws a thick outside border around the block:
'   rows firstRow..lastRow, cols firstCol..lastCol
' Used by payout sheets to visually frame the
' System/Final Doc Share column groups.
' =====================================================
Sub ApplyThickOutsideBorder(ws As Worksheet, firstRow As Long, lastRow As Long, _
                              firstCol As Long, lastCol As Long)
    With ws.Range(ws.Cells(firstRow, firstCol), ws.Cells(lastRow, lastCol))
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThick
        .Borders(xlEdgeTop).Color = RGB(0, 0, 0)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThick
        .Borders(xlEdgeBottom).Color = RGB(0, 0, 0)
        .Borders(xlEdgeLeft).LineStyle = xlContinuous
        .Borders(xlEdgeLeft).Weight = xlThick
        .Borders(xlEdgeLeft).Color = RGB(0, 0, 0)
        .Borders(xlEdgeRight).LineStyle = xlContinuous
        .Borders(xlEdgeRight).Weight = xlThick
        .Borders(xlEdgeRight).Color = RGB(0, 0, 0)
    End With
End Sub


' =====================================================
' HELPER: WRITE PACKAGE PAYOUT ROWS GROUPED BY DOCTOR
' Used by Package Payouts sections (PP and HMP).
' Column layout (30 cols):
'   A(1)  = Sr.No
'   B(2)  = UHID
'   C(3)  = Bill No
'   D(4)  = Discharge Date
'   E(5)  = Patient Name
'   F(6)  = Doctor Name
'   G(7)  = Surgery Name
'   H(8)  = System Doc Share  (computed, from rd(8))
'   I(9)  = Final Doc Share   (blank — manual entry)
'   J(10) = Surgery Package Amt (rd(7))
'   K(11) = Net Amount          (rd(6))
'   L(12) = LOS                 (rd(21))
'   M(13) = Company Name        (first word of rd(25))
'   N(14) = blank separator
'   O(15) = Asst. Doc Share     (rd(9))
'   P(16) = Anaesthetist Share  (rd(10))
'   Q(17) = Consultations       (rd(11))
'   R(18) = Radiology           (rd(12))
'   S(19) = Lab                 (rd(13))
'   T(20) = Pharmacy            (rd(14))
'   U(21) = Procedure Charges   (rd(15))
'   V(22) = All Else            (rd(16))
'   W(23) = Case Type           (rd(17))
'   X(24) = Doc Speciality      (rd(18))
'   Y(25) = Discharge Bed       (rd(19))
'   Z(26) = Discharge Ward      (rd(20))
'   AA(27)= Bill Type           (rd(22))
'   AB(28)= Individual Due      (rd(23))
'   AC(29)= Company Due         (rd(24))
'   AD(30)= (spare / future)
'
' rd index map (passed in from caller):
'   0=UHID 1=BillNo 2=Discharge 3=PatName 4=DocName 5=SurgName
'   6=NetAmt 7=SurgPkgCharges 8=DocShare 9=AsstShare 10=AnaShare
'   11=Consult 12=Radio 13=Lab 14=Pharma 15=Proc 16=AllElse
'   17=CaseType 18=DocSpec 19=Bed 20=Ward 21=LOS 22=BillType
'   23=IndvDue 24=CorpDue 25=CompName
'
' Rows within each doctor group sorted: plain rows first, blue (Corp+CR) last
' Col I(9)=Final Doc Share and Col N(14)=blank always colourless.
' =====================================================
Sub WritePP27Rows(ws As Worksheet, ByRef writeRow As Long, dictDocs As Object)
    ' Column layout (32 cols A-AF):
    '   A=Sr.No B=UHID C=Bill D=Discharge E=PatName F=DocName
    '   G=AdmittingDoctor H=SurgeryName
    '   I=SystemDocShare J=FinalDocShare K=SurgPkgAmt L=NetAmt
    '   M=BedType N=Surgery Level O=LOS P=CompanyName Q=(blank)
    '   R=AsstDocShare S=AnaShare T=Consult U=Radiology V=Lab W=Pharmacy
    '   X=ProcCharges Y=AllElse Z=CaseType AA=DocSpec AB=DischBed AC=DischWard
    '   AD=BillType AE=IndvDue AF=CorpDue
    '
    ' rd index: 26=AdmDoc  27=BedType  28=SurgeryLevel

    Dim PP_COLS As Long: PP_COLS = 32   ' A through AF

    Dim docKey As Variant, dCol As Collection, rd As Variant, srNo As Long

    For Each docKey In dictDocs.Keys
        srNo = 1: Set dCol = dictDocs(docKey)
        Dim ts As Long: ts = writeRow

        Dim ppBkt(1) As Collection
        Dim ppB As Long
        For ppB = 0 To 1: Set ppBkt(ppB) = New Collection: Next ppB
        For Each rd In dCol
            ppBkt(GetHighlightBucket(CStr(rd(1)), CStr(rd(25)))).Add rd
        Next rd

        For ppB = 0 To 1
            For Each rd In ppBkt(ppB)
                ws.Cells(writeRow, 1).Value = srNo
                ws.Cells(writeRow, 2).Value = rd(0)    ' B = UHID
                ws.Cells(writeRow, 3).Value = rd(29)   ' C = IPNo
                ws.Cells(writeRow, 4).Value = rd(1)    ' D = Bill No
                ws.Cells(writeRow, 5).Value = rd(2)    ' D = Discharge Date
                ws.Cells(writeRow, 6).Value = rd(3)    ' E = Patient Name
                ws.Cells(writeRow, 7).Value = rd(4)    ' F = Doctor Name
                ws.Cells(writeRow, 8).Value = rd(26)   ' G = Admitting Doctor
                ws.Cells(writeRow, 9).Value = rd(5)    ' H = Surgery Name
                ws.Cells(writeRow, 10).Value = Round(val(rd(8)), 0)    ' I = System Doc Share
                ' Col J(10) = Final Doc Share — copy of col I, italic, always colourless
                ws.Cells(writeRow, 11).Value = Round(val(rd(8)), 0)
                ws.Cells(writeRow, 11).Font.Italic = True
                ws.Cells(writeRow, 12).Value = Round(val(rd(7)), 0)   ' K = Surgery Package Amt
                ws.Cells(writeRow, 13).Value = Round(val(rd(6)), 0)   ' L = Net Amount
                ws.Cells(writeRow, 14).Value = rd(27)  ' M = BedType
                ws.Cells(writeRow, 15).Value = rd(28)  ' N = Surgery Level
                ws.Cells(writeRow, 16).Value = rd(21)  ' O = LOS
                ws.Cells(writeRow, 17).Value = FirstWord(CStr(rd(25))) ' P = Company Name
                ' Col 17 (Q) = blank separator
                ws.Cells(writeRow, 19).Value = Round(val(rd(9)), 0)   ' R = Asst. Doc Share
                ws.Cells(writeRow, 20).Value = Round(val(rd(10)), 0)  ' S = Anaesthetist Share
                ws.Cells(writeRow, 21).Value = Round(val(rd(11)), 0)  ' T = Consultations
                ws.Cells(writeRow, 22).Value = Round(val(rd(12)), 0)  ' U = Radiology
                ws.Cells(writeRow, 23).Value = Round(val(rd(13)), 0)  ' V = Lab
                ws.Cells(writeRow, 24).Value = Round(val(rd(14)), 0)  ' W = Pharmacy
                ws.Cells(writeRow, 25).Value = Round(val(rd(15)), 0)  ' X = Procedure Charges
                ws.Cells(writeRow, 26).Value = Round(val(rd(16)), 0)  ' Y = All Else
                ws.Cells(writeRow, 27).Value = rd(17)  ' Z = Case Type
                ws.Cells(writeRow, 28).Value = rd(18)  ' AA = Doc Speciality
                ws.Cells(writeRow, 29).Value = rd(19)  ' AB = Discharge Bed
                ws.Cells(writeRow, 30).Value = rd(20)  ' AC = Discharge Ward
                ws.Cells(writeRow, 31).Value = rd(22)  ' AD = Bill Type
                ws.Cells(writeRow, 32).Value = Round(val(rd(23)), 0)  ' AE = Individual Due
                ws.Cells(writeRow, 33).Value = Round(val(rd(24)), 0)  ' AF = Company Due
                ws.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                Dim nc As Long
                For nc = 10 To 11: ws.Cells(writeRow, nc).NumberFormat = "#,##0": Next nc
                For nc = 12 To 13: ws.Cells(writeRow, nc).NumberFormat = "#,##0": Next nc
                For nc = 19 To 26: ws.Cells(writeRow, nc).NumberFormat = "#,##0": Next nc
                ws.Cells(writeRow, 32).NumberFormat = "#,##0"
                ws.Cells(writeRow, 33).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(ws, writeRow, CStr(rd(1)), CStr(rd(25)), PP_COLS, rd(21))
                If IsNumeric(rd(21)) Then
                    If CDbl(rd(21)) <= 1 Then ws.Cells(writeRow, 16).Font.Bold = True
                End If
                ' Col J(10)=FinalDocShare and Col Q(17)=blank always colourless
                ws.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone
                ws.Cells(writeRow, 18).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: srNo = srNo + 1
            Next rd
        Next ppB

        With ws.Range(ws.Cells(writeRow, 1), ws.Cells(writeRow, PP_COLS))
            .Interior.Color = CLR_SUMMARY: .Font.Bold = True
        End With
        ws.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone
        ws.Cells(writeRow, 18).Interior.ColorIndex = xlColorIndexNone
        ws.Cells(writeRow, 1).Value = "Total - " & docKey
        ' Col J(10) and K(11): both blank — no sum in this column group
        ws.Cells(writeRow, 11).Value = ""
        ws.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone
        Dim sumC As Variant
        sumC = Array(12, 13, 19, 20, 21, 22, 23, 24, 25, 26, 32, 33)
        Dim sc As Variant
        For Each sc In sumC
            ws.Cells(writeRow, sc).Value = Application.Sum(ws.Range( _
                ws.Cells(ts, sc), ws.Cells(writeRow - 1, sc)))
            ws.Cells(writeRow, sc).NumberFormat = "#,##0"
        Next sc
        writeRow = writeRow + 1
    Next docKey

End Sub


' =====================================================
' SHARED UTILITY: BUILD BILL DETAIL DICTIONARIES
'
' Single O(n) pre-scan over fcData that builds five
' lookup dictionaries used by payout sheet builders.
' Replaces identical copy-pasted pre-scan blocks in
' CreateBuiltupSurgeons and CreatePkgSurgeons.
'
' dictSumRow  (UHID|Bill)            -> summary row index (Long)
' dictAsstAmt (UHID|Bill|ItemName)   -> first Asst Surgeon net amt
' dictAnaAmt  (UHID|Bill|ItemName)   -> first Anesthesia net amt
' dictOTAmt   (UHID|Bill)            -> OT charges running total
' dictConsultT(UHID|Bill)            -> consultations running total
'
' All five dicts must be pre-created by the caller with
' CompareMode = 1. Callers that don't need dictOTAmt can
' pass a throw-away empty dictionary — it will be populated
' but never read.
' =====================================================
Sub BuildBillDetailDicts(fcData As Variant, lastRowF As Long, _
                          dictSumRow  As Object, _
                          dictAsstAmt As Object, _
                          dictAnaAmt  As Object, _
                          dictOTAmt   As Object, _
                          dictConsultT As Object)

    Dim i      As Long
    Dim psBk   As String
    Dim psSvc  As String
    Dim psAmt  As Double
    Dim psItem As String

    For i = 2 To lastRowF
        psBk = Trim(CStr(fcData(i, FC_UHID))) & "|" & Trim(CStr(fcData(i, FC_BILLNO)))
        If psBk = "|" Then GoTo NextBDD

        If Trim(CStr(fcData(i, FC_SVCNAME))) = "" And Trim(CStr(fcData(i, FC_UHID))) <> "" Then
            If Not dictSumRow.exists(psBk) Then dictSumRow(psBk) = i
            GoTo NextBDD
        End If

        psSvc  = Trim(UCase(CStr(fcData(i, FC_SVCNAME))))
        psAmt  = val(fcData(i, FC_NETAMT))
        psItem = Trim(CStr(fcData(i, FC_ITEMNAME)))

        Select Case psSvc
            Case SVC_ASST_SURGEON
                Dim psAKey As String: psAKey = psBk & "|" & psItem
                If Not dictAsstAmt.exists(psAKey) Then dictAsstAmt(psAKey) = psAmt
            Case SVC_ANESTHESIA
                Dim psAnKey As String: psAnKey = psBk & "|" & psItem
                If Not dictAnaAmt.exists(psAnKey) Then dictAnaAmt(psAnKey) = psAmt
            Case SVC_OTCHARGES
                dictOTAmt(psBk) = val(IIf(dictOTAmt.exists(psBk), dictOTAmt(psBk), 0)) + psAmt
            Case SVC_CONSULTATIONS
                dictConsultT(psBk) = val(IIf(dictConsultT.exists(psBk), dictConsultT(psBk), 0)) + psAmt
        End Select
NextBDD:
    Next i

End Sub

' =====================================================
' STANDARD COLUMN WIDTHS FOR OUTPUT SHEETS
' cols 1-4 = 10, cols 5..(sysDocShareCol-1) = 15,
' cols sysDocShareCol..totalCols = 10
' =====================================================
Public Sub ApplyStdColWidths(ws As Worksheet, totalCols As Long, sysDocShareCol As Long)
    Dim c As Long
    For c = 1 To totalCols
        ws.Columns(c).ColumnWidth = IIf(c <= 4 Or c >= sysDocShareCol, 10, 15)
    Next c
End Sub
