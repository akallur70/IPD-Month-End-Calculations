Attribute VB_Name = "BuiltupSheets"
Option Explicit

Public Function GetBuiltupSurgeonsHeaders(ByVal systemName As String) As Variant
    GetBuiltupSurgeonsHeaders = GetSheetHeaders(systemName, SHEET_BLDUP_SURGEONS)
End Function

Public Function GetBuiltupSurgeonsTabColor(ByVal systemName As String) As Long
    GetBuiltupSurgeonsTabColor = GetSheetTabColor(systemName, SHEET_BLDUP_SURGEONS)
End Function

'
' Row 1  = Column headers (frozen)
' Row 2  = Section header "Surgeon Payouts"
' Row 3+ = Data
'
' Column layout (main section, 29 cols):
'   A=Sr.No  B=UHID  C=Bill No  D=Discharge Date  E=Patient Name
'   F=Doctor Name  G=Surgery Name  H=Doc Share  I=(blank)
'   J=Net Amount  K=LOS  L=Company Name  M=(blank)
'   N=Asst. Doc Share  O=Anaesthetist Share
'   P=Consultations  Q=Radiology  R=Lab  S=Pharmacy
'   T=Procedure Charges  U=All Else  V=OTCharges Net
'   W=Case Type  X=Doc Speciality  Y=Discharge Bed  Z=Discharge Ward
'   AA=Bill Type  AB=Individual Due  AC=Company Due
'
' Sub-sections: 12 cols (11 data + 1 blank after Company Name)
' Highlight: Yellow=LOS<=1, Blue=Corp, Purple=both (cols 1-12 / 1-29)
' Column widths: 25 chars except A(1) E(5) G(7) W(23) Y(25) = AutoFit
' =====================================================
Sub CreateBuiltupSurgeons()

    Dim wsF As Worksheet, wsSP As Worksheet
    Dim lastRowF As Long
    Dim i As Long, k As Long





    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found. Please run All Modules first.", vbExclamation, "Builtup Surgeons"
        GoTo SPCleanup
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_BLDUP_SURGEONS).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsSP = GetTargetWB().Sheets.Add
    wsSP.name = SHEET_BLDUP_SURGEONS
    wsSP.Tab.Color = GetBuiltupSurgeonsTabColor(GetCurrentHospitalSystem())

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row

    ' -------------------------------------------------------
    ' PERFORMANCE: read entire FinalClean into a Variant array.
    ' All subsequent loops index fcData(row, col) instead of
    ' making individual wsF.Cells(row, col).Value COM calls.
    ' -------------------------------------------------------
    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    ' Build IP Bill Discount, Gross Amount and Net Amount dictionaries
    Dim dictIPDiscount_SP As Object: Set dictIPDiscount_SP = BuildIPDiscountDict()
    Dim dictIPGross_SP    As Object: Set dictIPGross_SP = BuildIPGrossDict()
    Dim dictIPNet_SP      As Object: Set dictIPNet_SP = BuildIPNetAmountDict()

    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict

    Dim isBorse As Boolean: isBorse = (UCase(GetCurrentHospitalSystem()) = UCase(SYS_BORSE))
    Dim co      As Long:    co = IIf(isBorse, 3, 0)        ' column offset: Borse removes 3 cols (L/M/N)
    Dim spCols  As Long:    spCols = IIf(isBorse, 33, SP_COLS)

    Dim dictSPBills As Object
    Set dictSPBills = CreateObject("Scripting.Dictionary"): dictSPBills.CompareMode = 1
    Dim cK As Variant
    For Each cK In dictClass.Keys
        If CStr(dictClass(cK)) = BCLASS_SP Then dictSPBills(CStr(cK)) = True
    Next cK

    If dictSPBills.Count = 0 Then
        Dim totalBills As Long: totalBills = dictClass.Count
        Dim ppCount As Long: ppCount = 0
        Dim phCount As Long: phCount = 0
        Dim edCount As Long: edCount = 0
        Dim ivfCount As Long: ivfCount = 0
        Dim hmpCount As Long: hmpCount = 0
        For Each cK In dictClass.Keys
            Select Case CStr(dictClass(cK))
                Case BCLASS_PP:  ppCount = ppCount + 1
                Case BCLASS_PH:  phCount = phCount + 1
                Case BCLASS_ED:  edCount = edCount + 1
                Case BCLASS_IVF: ivfCount = ivfCount + 1
                Case BCLASS_HMP: hmpCount = hmpCount + 1
            End Select
        Next cK
        MsgBox "No SP (Surgeon Payout) bills found — Builtup sheets will be empty." & vbNewLine & vbNewLine & _
               "Total bills: " & totalBills & vbNewLine & _
               "  PP (Package):   " & ppCount & vbNewLine & _
               "  PH (Physician): " & phCount & vbNewLine & _
               "  ED (Casualty):  " & edCount & vbNewLine & _
               "  IVF:            " & ivfCount & vbNewLine & _
               "  HMP:            " & hmpCount & vbNewLine & vbNewLine & _
               "Bills with both SurgeonFee Net AND Surgery Package rows classify as PP (Package) — " & vbNewLine & _
               "not SP. Run DiagnoseCoverage for the full bill-by-bill breakdown.", _
               vbInformation, "Builtup Surgeons — No SP Bills"
        GoTo SPCleanup
    End If

    Dim dictBillAmts As Object
    Set dictBillAmts = CreateObject("Scripting.Dictionary"): dictBillAmts.CompareMode = 1
    ' Build helper objects once — passed into every ComputeBillAmounts call
    Dim spSumRowDict As Object:   Set spSumRowDict = BuildSumRowDict(fcData, lastRowF)
    Dim spAllElseSvcs As Variant: spAllElseSvcs = GetAllElseServices()
    Dim spBkVar As Variant
    For Each spBkVar In dictSPBills.Keys
        Dim spPts As Variant: spPts = Split(CStr(spBkVar), "|")
        dictBillAmts(CStr(spBkVar)) = ComputeBillAmounts(fcData, spSumRowDict, spAllElseSvcs, CStr(spPts(0)), CStr(spPts(1)))
    Next spBkVar

    Dim dictSumRow   As Object: Set dictSumRow = CreateObject("Scripting.Dictionary"): dictSumRow.CompareMode = 1
    Dim dictAsstAmt  As Object: Set dictAsstAmt = CreateObject("Scripting.Dictionary"): dictAsstAmt.CompareMode = 1
    Dim dictAnaAmt   As Object: Set dictAnaAmt = CreateObject("Scripting.Dictionary"): dictAnaAmt.CompareMode = 1
    Dim dictOTAmt    As Object: Set dictOTAmt = CreateObject("Scripting.Dictionary"): dictOTAmt.CompareMode = 1
    Dim dictConsultT As Object: Set dictConsultT = CreateObject("Scripting.Dictionary"): dictConsultT.CompareMode = 1
    Call BuildBillDetailDicts(fcData, lastRowF, dictSumRow, dictAsstAmt, dictAnaAmt, dictOTAmt, dictConsultT)

    ' =============================================
    ' SECTION 1: SURGEON PAYOUTS (MAIN)
    ' Row 1 = col headers (frozen), Row 2 = section banner, Row 3+ = data
    ' =============================================
    Dim writeRow As Long: writeRow = 1

    ' Row 1: column headers - written first so this row is frozen
    Dim spHdr As Variant
    spHdr = GetBuiltupSurgeonsHeaders(GetCurrentHospitalSystem())
    Call WriteColHeaders(wsSP, writeRow, spHdr)


    ' Freeze row 1
    wsSP.Activate
    wsSP.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsSP.Cells(writeRow, 1).Select

    Dim dictDocs As Object
    Set dictDocs = CreateObject("Scripting.Dictionary"): dictDocs.CompareMode = 1
    Dim dictFirstSurg As Object
    Set dictFirstSurg = CreateObject("Scripting.Dictionary"): dictFirstSurg.CompareMode = 1

    For i = 2 To lastRowF
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) = SVC_SURGEONFEE Then
            Dim spU As String: spU = Trim(CStr(fcData(i, FC_UHID)))
            Dim spB As String: spB = Trim(CStr(fcData(i, FC_BILLNO)))
            If Not BillPassesFilter(spB) Then GoTo NextSurgRow
            Dim spBk As String: spBk = spU & "|" & spB
            If Not dictBillAmts.exists(spBk) Then GoTo NextSurgRow

            Dim spDoc     As String: spDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
            If UCase(spDoc) = "DR.RMO" Or UCase(spDoc) = "RMO" Or _
               UCase(spDoc) = "DR.CASUALTY DOCTOR" Or UCase(spDoc) = "CASUALTY DOCTOR" Then GoTo NextSurgRow
            Dim spItem    As String: spItem = Trim(CStr(fcData(i, FC_ITEMNAME)))
            Dim spSurgAmt As Double: spSurgAmt = val(fcData(i, FC_NETAMT))

            ' O(1) dict lookups replace 3 inner O(n) loops
            Dim spAsstKey As String: spAsstKey = spBk & "|" & spItem
            Dim spAsstAmt As Double: spAsstAmt = IIf(dictAsstAmt.exists(spAsstKey), val(dictAsstAmt(spAsstKey)), 0)
            Dim spAnaAmt  As Double: spAnaAmt = IIf(dictAnaAmt.exists(spAsstKey), val(dictAnaAmt(spAsstKey)), 0)
            Dim spOTAmt   As Double: spOTAmt = IIf(dictOTAmt.exists(spBk), val(dictOTAmt(spBk)), 0)

            Dim spIsFirst As Boolean: spIsFirst = Not dictFirstSurg.exists(spBk)
            If spIsFirst Then dictFirstSurg(spBk) = True

            Dim spBA As Variant: spBA = dictBillAmts(spBk)

            ' O(1) summary row lookup replaces FindSummaryRow O(n) scan
            Dim spSumRow As Long: spSumRow = IIf(dictSumRow.exists(spBk), CLng(dictSumRow(spBk)), 0)

            Dim spConsultTotal As Double
            spConsultTotal = IIf(dictConsultT.exists(spBk), val(dictConsultT(spBk)), 0)

            Dim rdSP(29) As Variant
            rdSP(0) = spU:   rdSP(1) = spB
            rdSP(29) = fcData(i, FC_IPNO)              ' IPNo
            rdSP(2) = fcData(i, FC_DISCHARGE)
            rdSP(3) = fcData(i, FC_PATNAME)
            rdSP(4) = spDoc
            rdSP(5) = Trim(CStr(fcData(i, FC_ADMDOC)))   ' Admitting Doctor
            rdSP(6) = spItem
            rdSP(7) = spSurgAmt                          ' System Doc Share — per row
            rdSP(8) = spBA(7)                            ' Net Amount — same for all rows of this bill
            rdSP(12) = spAsstAmt                         ' Asst. Doc Share — per row (matched by surgery name)
            rdSP(13) = spAnaAmt                          ' Anaesthetist Share — per row
            rdSP(14) = spConsultTotal                    ' Consultations — same for all rows
            rdSP(15) = spBA(4)                           ' Radiology — same for all rows
            rdSP(16) = spBA(5)                           ' Laboratory — same for all rows
            rdSP(17) = spBA(6)                           ' Pharmacy — same for all rows
            rdSP(18) = spBA(2)                           ' Procedure Charges — same for all rows
            rdSP(19) = spBA(3)                           ' All Else — same for all rows
            rdSP(20) = spOTAmt                           ' OTCharges Net — same for all rows
            If spSumRow > 0 Then
                rdSP(9) = val(fcData(spSumRow, FC_LOS))               ' LOS — same for all rows
                rdSP(10) = FirstWord(CStr(fcData(spSumRow, FC_COMP))) ' Company — same for all rows
                rdSP(11) = fcData(spSumRow, FC_BEDTYPE)               ' BedType — same for all rows
                rdSP(21) = fcData(spSumRow, 24)                       ' Case Type — same for all rows
                rdSP(23) = fcData(spSumRow, FC_DISCHBED)              ' Discharge Bed — same for all rows
                rdSP(24) = fcData(spSumRow, FC_DISCHWARD)             ' Discharge Ward — same for all rows
                rdSP(25) = fcData(spSumRow, FC_BILLTYPE)              ' Bill Type — same for all rows
                rdSP(26) = fcData(spSumRow, 36)                       ' Individual Due — same for all rows
                rdSP(27) = fcData(spSumRow, 37)                       ' Company Due — same for all rows
                ' Doc Speciality (22) and Surgery Level (28) — surgery-specific, first row only
                rdSP(22) = IIf(spIsFirst, fcData(spSumRow, 25), "")           ' Doc Speciality
                rdSP(28) = IIf(spIsFirst, fcData(spSumRow, FC_SURGERYLEVEL), "") ' Surgery Level
            Else
                rdSP(9) = "":  rdSP(10) = "": rdSP(11) = ""
                rdSP(21) = "": rdSP(22) = "": rdSP(23) = "": rdSP(24) = ""
                rdSP(25) = "": rdSP(26) = "": rdSP(27) = "": rdSP(28) = ""
            End If

            If Not dictDocs.exists(spDoc) Then
                Dim newSPCol As Collection: Set newSPCol = New Collection
                dictDocs.Add spDoc, newSPCol
            End If
            dictDocs(spDoc).Add rdSP
        End If
NextSurgRow:
    Next i

    Dim docKey As Variant, docCol As Collection, rd As Variant, srNo As Long
    srNo = 1
    For Each docKey In dictDocs.Keys
        Set docCol = dictDocs(docKey)
        Dim spTotalStart As Long: spTotalStart = writeRow

        ' Sort rows into 2 buckets: 0=plain (first), 1=blue Corp+CR (last)
        Dim spBkt(1) As Collection
        Dim spBkt_i As Long
        For spBkt_i = 0 To 1: Set spBkt(spBkt_i) = New Collection: Next spBkt_i
        For Each rd In docCol
            spBkt(GetHighlightBucket(CStr(rd(1)), CStr(rd(10)))).Add rd
        Next rd

        ' Write in order: plain first, blue last
        For spBkt_i = 0 To 1
            For Each rd In spBkt(spBkt_i)
                wsSP.Cells(writeRow, 1).Value = srNo
                wsSP.Cells(writeRow, 2).Value = rd(0):  wsSP.Cells(writeRow, 3).Value = rd(29): wsSP.Cells(writeRow, 4).Value = rd(1)
                wsSP.Cells(writeRow, 5).Value = rd(2):  wsSP.Cells(writeRow, 6).Value = rd(3)
                wsSP.Cells(writeRow, 7).Value = rd(4)
                wsSP.Cells(writeRow, 8).Value = rd(5)
                wsSP.Cells(writeRow, 9).Value = rd(6)
                wsSP.Cells(writeRow, 10).Value = Round(val(rd(7)), 0)   ' System Doc Share
                ' Col 11 = Final Doc Share (non-Borse) / Final Payout (Borse) — copy of col 10, italic
                wsSP.Cells(writeRow, 11).Value = Round(val(rd(7)), 0)
                wsSP.Cells(writeRow, 11).Font.Italic = True
                ' Cols 12-14 (non-Borse): Referral Doc, 10% Affiliation, Final Payout — blank manual entry
                ' Borse: these 3 cols removed; all subsequent cols shift left by co=3
                wsSP.Cells(writeRow, 15 - co).Value = ""   ' Net Amount (written below from dictIPNet)
                wsSP.Cells(writeRow, 16 - co).Value = ""   ' Discount (written below from dictIPDiscount)
                wsSP.Cells(writeRow, 17 - co).Value = ""   ' Gross Amount (written below from dictIPGross)
                wsSP.Cells(writeRow, 18 - co).Value = rd(11) ' BedType
                wsSP.Cells(writeRow, 19 - co).Value = rd(28) ' Surgery Level
                wsSP.Cells(writeRow, 20 - co).Value = rd(9)  ' LOS
                wsSP.Cells(writeRow, 21 - co).Value = rd(10) ' Company Name
                ' blank separator col (22 - co)
                wsSP.Cells(writeRow, 23 - co).Value = Round(val(rd(12)), 0) ' Asst. Doc Share
                wsSP.Cells(writeRow, 24 - co).Value = Round(val(rd(13)), 0) ' Anaesthetist Share
                wsSP.Cells(writeRow, 25 - co).Value = Round(val(rd(14)), 0) ' Consultations
                wsSP.Cells(writeRow, 26 - co).Value = Round(val(rd(15)), 0) ' Radiology
                wsSP.Cells(writeRow, 27 - co).Value = Round(val(rd(16)), 0) ' Lab
                wsSP.Cells(writeRow, 28 - co).Value = Round(val(rd(17)), 0) ' Pharmacy
                wsSP.Cells(writeRow, 29 - co).Value = Round(val(rd(18)), 0) ' Procedure Charges
                wsSP.Cells(writeRow, 30 - co).Value = Round(val(rd(19)), 0) ' All Else
                wsSP.Cells(writeRow, 31 - co).Value = Round(val(rd(20)), 0) ' OTCharges Net
                wsSP.Cells(writeRow, 32 - co).Value = rd(21) ' Case Type
                wsSP.Cells(writeRow, 33 - co).Value = rd(22) ' Doc Speciality
                wsSP.Cells(writeRow, 34 - co).Value = rd(23) ' Discharge Bed
                wsSP.Cells(writeRow, 35 - co).Value = rd(24) ' Discharge Ward
                wsSP.Cells(writeRow, 36 - co).Value = rd(25) ' Bill Type
                wsSP.Cells(writeRow, 37 - co).Value = Round(val(rd(26)), 0) ' Individual Due
                wsSP.Cells(writeRow, 38 - co).Value = Round(val(rd(27)), 0) ' Company Due
                ' Write Net Amount, Discount and Gross Amount from IP Bill
                If dictIPNet_SP.exists(CStr(rd(0)) & "|" & CStr(rd(1))) Then _
                    wsSP.Cells(writeRow, 15 - co).Value = dictIPNet_SP(CStr(rd(0)) & "|" & CStr(rd(1)))
                If dictIPDiscount_SP.exists(CStr(rd(0)) & "|" & CStr(rd(1))) Then _
                    wsSP.Cells(writeRow, 16 - co).Value = dictIPDiscount_SP(CStr(rd(0)) & "|" & CStr(rd(1)))
                If dictIPGross_SP.exists(CStr(rd(0)) & "|" & CStr(rd(1))) Then _
                    wsSP.Cells(writeRow, 17 - co).Value = dictIPGross_SP(CStr(rd(0)) & "|" & CStr(rd(1)))
                wsSP.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                wsSP.Cells(writeRow, 10).NumberFormat = "#,##0"
                wsSP.Cells(writeRow, 11).NumberFormat = "#,##0"
                wsSP.Cells(writeRow, 15 - co).NumberFormat = "#,##0"
                Dim spNC As Long
                For spNC = 22 - co To 30 - co: wsSP.Cells(writeRow, spNC).NumberFormat = "#,##0": Next spNC
                wsSP.Cells(writeRow, 37 - co).NumberFormat = "#,##0"
                wsSP.Cells(writeRow, 38 - co).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsSP, writeRow, CStr(rd(1)), CStr(rd(10)), spCols, rd(9))
                If IsNumeric(rd(9)) Then If CDbl(rd(9)) <= 1 Then wsSP.Cells(writeRow, 20 - co).Font.Bold = True
                ' Col 11 follows ApplySPRowHighlight (no clear — intentional)
                ' Non-Borse col 14 (Final Payout manual entry) = always uncoloured
                If Not isBorse Then wsSP.Cells(writeRow, 14).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: srNo = srNo + 1
            Next rd
        Next spBkt_i

    Next docKey

    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsSP.Delete
        Application.DisplayAlerts = True
        GoTo SPCleanup
    End If

    Call ApplyBorders(wsSP, 3, writeRow - 1, spCols)
    ' Thick outside border: cols J-K for Borse (10-11), cols J-N otherwise (10-14)
    Call ApplyThickOutsideBorder(wsSP, 1, writeRow - 1, 10, IIf(isBorse, 11, 14))

    Call ApplyStdColWidths(wsSP, spCols, 10)
    wsSP.Cells(1, 1).Select: wsSP.Activate

SPCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub
' =====================================================
' BUILTUP ASST. SURGEONS
' =====================================================
Sub CreateBuiltupAsstSurgeons()

    Dim wsF As Worksheet, wsSP As Worksheet
    Dim lastRowF As Long, i As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0
    If wsF Is Nothing Then MsgBox "FinalClean not found.", vbExclamation, "Builtup Asst. Surgeons": GoTo AsstCleanup

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_BLDUP_ASST).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsSP = GetTargetWB().Sheets.Add
    wsSP.name = SHEET_BLDUP_ASST
    wsSP.Tab.Color = GetCurrentTabColor(SHEET_BLDUP_ASST)

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row
    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    ' Build IP Bill Discount dictionary
    Dim dictIPDiscount_A As Object: Set dictIPDiscount_A = BuildIPDiscountDict()


    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict
    Dim dictSPBills As Object: Set dictSPBills = CreateObject("Scripting.Dictionary"): dictSPBills.CompareMode = 1
    Dim cK As Variant
    For Each cK In dictClass.Keys
        If CStr(dictClass(cK)) = BCLASS_SP Then dictSPBills(CStr(cK)) = True
    Next cK
    Dim dictBillAmts As Object: Set dictBillAmts = CreateObject("Scripting.Dictionary"): dictBillAmts.CompareMode = 1
    Dim spSumRowDict As Object: Set spSumRowDict = BuildSumRowDict(fcData, lastRowF)
    Dim spAllElseSvcs As Variant: spAllElseSvcs = GetAllElseServices()
    Dim spBkVar As Variant
    For Each spBkVar In dictSPBills.Keys
        Dim spPts As Variant: spPts = Split(CStr(spBkVar), "|")
        dictBillAmts(CStr(spBkVar)) = ComputeBillAmounts(fcData, spSumRowDict, spAllElseSvcs, CStr(spPts(0)), CStr(spPts(1)))
    Next spBkVar
    Dim dictSumRow As Object: Set dictSumRow = CreateObject("Scripting.Dictionary"): dictSumRow.CompareMode = 1
    ' Also build surgeon fee amount dict — keyed UHID|BillNo -> SurgeonFee Net amount.
    ' Used to compute Asst col J as 30% of the matching surgeon's fee.
    Dim dictSurgFeeAmt As Object: Set dictSurgFeeAmt = CreateObject("Scripting.Dictionary"): dictSurgFeeAmt.CompareMode = 1
    Dim preScanI As Long
    For preScanI = 2 To lastRowF
        Dim psBk As String
        psBk = Trim(CStr(fcData(preScanI, FC_UHID))) & "|" & Trim(CStr(fcData(preScanI, FC_BILLNO)))
        If psBk = "|" Then GoTo NextPS_Asst
        If Trim(CStr(fcData(preScanI, FC_SVCNAME))) = "" And Trim(CStr(fcData(preScanI, FC_UHID))) <> "" Then
            If Not dictSumRow.exists(psBk) Then dictSumRow(psBk) = preScanI
        ElseIf Trim(UCase(CStr(fcData(preScanI, FC_SVCNAME)))) = SVC_SURGEONFEE Then
            ' Accumulate — a bill can have multiple SurgeonFee Net rows
            dictSurgFeeAmt(psBk) = val(IIf(dictSurgFeeAmt.exists(psBk), dictSurgFeeAmt(psBk), 0)) + val(fcData(preScanI, FC_NETAMT))
        End If
NextPS_Asst:
    Next preScanI

    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsSP, writeRow, GetCurrentHeaders(SHEET_BLDUP_ASST))

    ' Build IP Bill Gross Amount and Net Amount dictionaries
    Dim dictIPGross_A As Object: Set dictIPGross_A = BuildIPGrossDict()
    Dim dictIPNet_A   As Object: Set dictIPNet_A = BuildIPNetAmountDict()
    wsSP.Activate: wsSP.Rows(2).Select: ActiveWindow.FreezePanes = True
    wsSP.Cells(1, 1).Select

    Dim dictAsst As Object: Set dictAsst = CreateObject("Scripting.Dictionary"): dictAsst.CompareMode = 1
    For i = 2 To lastRowF
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) = SVC_ASST_SURGEON Then
            Dim aAmt As Double: aAmt = val(fcData(i, FC_NETAMT))
            If aAmt > 0 Then
                Dim aBk As String: aBk = Trim(CStr(fcData(i, FC_UHID))) & "|" & Trim(CStr(fcData(i, FC_BILLNO)))
                If Not BillPassesFilter(Trim(CStr(fcData(i, FC_BILLNO)))) Then GoTo NextAsstRow2
                If Not dictBillAmts.exists(aBk) Then GoTo NextAsstRow2
                Dim aDoc As String: aDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
                If UCase(Replace(aDoc, " ", "")) = "SVHDOCTOR" Then GoTo NextAsstRow2
                If UCase(aDoc) = "DR.RMO" Or UCase(aDoc) = "RMO" Or _
                   UCase(aDoc) = "DR.CASUALTY DOCTOR" Or UCase(aDoc) = "CASUALTY DOCTOR" Then GoTo NextAsstRow2
                Dim aSumRow As Long: aSumRow = IIf(dictSumRow.exists(aBk), CLng(dictSumRow(aBk)), 0)
                Dim aNetAmt As Double: aNetAmt = 0
                Dim aLOS As Variant: aLOS = ""
                Dim aComp As String: aComp = ""
                Dim aSurgLvl As String: aSurgLvl = ""
                If aSumRow > 0 Then
                    aNetAmt = val(fcData(aSumRow, FC_NETAMT))
                    aLOS = val(fcData(aSumRow, FC_LOS))
                    aComp = FirstWord(CStr(fcData(aSumRow, FC_COMP)))
                    aSurgLvl = CStr(fcData(aSumRow, FC_SURGERYLEVEL))
                End If
                Dim aRow(14) As Variant
                aRow(0) = Trim(CStr(fcData(i, FC_UHID))): aRow(1) = Trim(CStr(fcData(i, FC_BILLNO)))
                aRow(14) = fcData(i, FC_IPNO)   'IPNo
                aRow(2) = fcData(i, FC_DISCHARGE): aRow(3) = fcData(i, FC_PATNAME)
                aRow(4) = aDoc: aRow(5) = Trim(CStr(fcData(i, FC_ADMDOC)))
                aRow(6) = fcData(i, FC_ITEMNAME): aRow(7) = aAmt: aRow(8) = aNetAmt
                aRow(9) = aLOS: aRow(10) = aComp
                If aSumRow > 0 Then aRow(11) = fcData(aSumRow, FC_BEDTYPE) Else aRow(11) = ""
                aRow(12) = aSurgLvl
                ' aRow(13) = matching surgeon's SurgeonFee Net total for this bill
                aRow(13) = IIf(dictSurgFeeAmt.exists(aBk), val(dictSurgFeeAmt(aBk)), 0)
                If Not dictAsst.exists(aDoc) Then
                    Dim newAC As Collection: Set newAC = New Collection
                    dictAsst.Add aDoc, newAC
                End If
                dictAsst(aDoc).Add aRow
            End If
        End If
NextAsstRow2:
    Next i

    Dim isBorseA As Boolean: isBorseA = (UCase(GetCurrentHospitalSystem()) = UCase(SYS_BORSE))
    Dim aKey As Variant, aCol As Collection, ar As Variant, aSrNo As Long
    aSrNo = 1
    For Each aKey In dictAsst.Keys
        Set aCol = dictAsst(aKey)
        Dim aTS As Long: aTS = writeRow
        Dim aBkt(1) As Collection
        Dim aB As Long
        For aB = 0 To 1: Set aBkt(aB) = New Collection: Next aB
        For Each ar In aCol: aBkt(GetHighlightBucket(CStr(ar(1)), CStr(ar(10)))).Add ar: Next ar
        For aB = 0 To 1
            For Each ar In aBkt(aB)
                wsSP.Cells(writeRow, 1).Value = aSrNo
                wsSP.Cells(writeRow, 2).Value = ar(0): wsSP.Cells(writeRow, 3).Value = ar(14): wsSP.Cells(writeRow, 4).Value = ar(1)
                wsSP.Cells(writeRow, 5).Value = ar(2): wsSP.Cells(writeRow, 6).Value = ar(3)
                wsSP.Cells(writeRow, 7).Value = ar(4): wsSP.Cells(writeRow, 8).Value = ar(5)
                wsSP.Cells(writeRow, 9).Value = ar(6)
                wsSP.Cells(writeRow, 10).Value = Round(val(ar(7)), 0)
                ' Col J(10) = 30% of the matching surgeon's SurgeonFee Net (col M of Builtup Surgeons)
                wsSP.Cells(writeRow, 11).Value = IIf(isBorseA, Round(val(ar(7)), 0), Round(val(ar(13)) * 0.3, 0)): wsSP.Cells(writeRow, 11).Font.Italic = True
                wsSP.Cells(writeRow, 12).Value = ""  ' K = Net Amount (written below from dictIPNet)
                wsSP.Cells(writeRow, 13).Value = ""  ' L = Discount (written below)
                wsSP.Cells(writeRow, 14).Value = ""  ' M = Gross Amount (written below)
                wsSP.Cells(writeRow, 15).Value = ar(11)
                wsSP.Cells(writeRow, 16).Value = ar(12)
                wsSP.Cells(writeRow, 17).Value = ar(9)
                wsSP.Cells(writeRow, 18).Value = ar(10)
                wsSP.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                wsSP.Cells(writeRow, 10).NumberFormat = "#,##0": wsSP.Cells(writeRow, 11).NumberFormat = "#,##0": wsSP.Cells(writeRow, 12).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsSP, writeRow, CStr(ar(1)), CStr(ar(10)), 18, ar(9))
                If IsNumeric(ar(9)) Then If CDbl(ar(9)) <= 1 Then wsSP.Cells(writeRow, 17).Font.Bold = True
                If dictIPNet_A.exists(CStr(ar(0)) & "|" & CStr(ar(1))) Then _
                    wsSP.Cells(writeRow, 12).Value = dictIPNet_A(CStr(ar(0)) & "|" & CStr(ar(1)))
                If dictIPDiscount_A.exists(CStr(ar(0)) & "|" & CStr(ar(1))) Then _
                    wsSP.Cells(writeRow, 13).Value = dictIPDiscount_A(CStr(ar(0)) & "|" & CStr(ar(1)))
                If dictIPGross_A.exists(CStr(ar(0)) & "|" & CStr(ar(1))) Then _
                    wsSP.Cells(writeRow, 14).Value = dictIPGross_A(CStr(ar(0)) & "|" & CStr(ar(1)))
                wsSP.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone
                wsSP.Cells(writeRow, 19).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: aSrNo = aSrNo + 1
            Next ar
        Next aB
    Next aKey
    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsSP.Delete
        Application.DisplayAlerts = True
        GoTo AsstCleanup
    End If

    Call ApplyBorders(wsSP, 3, writeRow - 1, 19)
    Call ApplyThickOutsideBorder(wsSP, 1, writeRow - 1, 10, 11)
    Call ApplyStdColWidths(wsSP, 19, 10)
    wsSP.Cells(1, 1).Select: wsSP.Activate

AsstCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub
' =====================================================
' BUILTUP CONSULTATIONS
' =====================================================
Sub CreateBuiltupConsultations()
    Dim wsF As Worksheet, wsSP As Worksheet, lastRowF As Long, i As Long
    Application.ScreenUpdating = False: Application.EnableEvents = False: Application.Calculation = xlCalculationManual
    On Error Resume Next: Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN): On Error GoTo 0
    If wsF Is Nothing Then MsgBox "FinalClean not found.", vbExclamation, "Builtup Consultations": GoTo ConsultCleanup
    On Error Resume Next: Application.DisplayAlerts = False: ThisWorkbook.Sheets(SHEET_BLDUP_CONSULT).Delete: Application.DisplayAlerts = True: On Error GoTo 0
    Set wsSP = GetTargetWB().Sheets.Add: wsSP.name = SHEET_BLDUP_CONSULT
    wsSP.Tab.Color = GetCurrentTabColor(SHEET_BLDUP_CONSULT)
    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row
    Dim fcData As Variant: fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value
    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict
    Dim dictSPBills As Object: Set dictSPBills = CreateObject("Scripting.Dictionary"): dictSPBills.CompareMode = 1
    Dim cK As Variant
    For Each cK In dictClass.Keys
        If CStr(dictClass(cK)) = BCLASS_SP Then dictSPBills(CStr(cK)) = True
    Next cK
    Dim dictBillAmts As Object: Set dictBillAmts = CreateObject("Scripting.Dictionary"): dictBillAmts.CompareMode = 1
    Dim spSumRowDict As Object: Set spSumRowDict = BuildSumRowDict(fcData, lastRowF)
    Dim spAllElseSvcs As Variant: spAllElseSvcs = GetAllElseServices()
    Dim spBkVar As Variant: For Each spBkVar In dictSPBills.Keys: Dim spPts As Variant: spPts = Split(CStr(spBkVar), "|"): dictBillAmts(CStr(spBkVar)) = ComputeBillAmounts(fcData, spSumRowDict, spAllElseSvcs, CStr(spPts(0)), CStr(spPts(1))): Next spBkVar
    Dim dictSumRow As Object: Set dictSumRow = CreateObject("Scripting.Dictionary"): dictSumRow.CompareMode = 1
    Dim preScanI As Long
    For preScanI = 2 To lastRowF
        Dim psBk As String: psBk = Trim(CStr(fcData(preScanI, FC_UHID))) & "|" & Trim(CStr(fcData(preScanI, FC_BILLNO)))
        If psBk <> "|" And Trim(CStr(fcData(preScanI, FC_SVCNAME))) = "" And Trim(CStr(fcData(preScanI, FC_UHID))) <> "" Then
            If Not dictSumRow.exists(psBk) Then dictSumRow(psBk) = preScanI
        End If
    Next preScanI

    ' Build IP Bill Discount dictionary
    Dim dictIPDiscount_C As Object: Set dictIPDiscount_C = BuildIPDiscountDict()
    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsSP, writeRow, GetCurrentHeaders(SHEET_BLDUP_CONSULT))

    ' Build IP Bill Gross Amount and Net Amount dictionaries
    Dim dictIPGross_C As Object: Set dictIPGross_C = BuildIPGrossDict()
    Dim dictIPNet_C   As Object: Set dictIPNet_C = BuildIPNetAmountDict()
    wsSP.Activate: wsSP.Rows(2).Select: ActiveWindow.FreezePanes = True: wsSP.Cells(1, 1).Select
    Dim dictSurgName As Object: Set dictSurgName = CreateObject("Scripting.Dictionary"): dictSurgName.CompareMode = 1
    For i = 2 To lastRowF
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) = SVC_SURGEONFEE Then
            Dim cbk As String: cbk = Trim(CStr(fcData(i, FC_UHID))) & "|" & Trim(CStr(fcData(i, FC_BILLNO)))
            If dictBillAmts.exists(cbk) And Not dictSurgName.exists(cbk) Then dictSurgName(cbk) = Trim(CStr(fcData(i, FC_ITEMNAME)))
        End If
    Next i

    ' Build Surgeon Doctor dict from Breakup sheet col O (SurgeryDoctorName)
    Dim dictSurgDoc As Object: Set dictSurgDoc = CreateObject("Scripting.Dictionary"): dictSurgDoc.CompareMode = 1
    Dim wsBreakup As Worksheet
    On Error Resume Next: Set wsBreakup = ThisWorkbook.Sheets("Breakup"): On Error GoTo 0
    If Not wsBreakup Is Nothing Then
        Dim idxBrk As Object: Set idxBrk = BuildColIndex(wsBreakup)
        Dim brkUHID   As Long: brkUHID = ColNum(idxBrk, "UHID")
        Dim brkInv    As Long: brkInv = ColNum(idxBrk, "InvoiceNo")
        Dim brkSurgDr As Long: brkSurgDr = ColNum(idxBrk, "SurgeryDoctorName")
        Dim lastRowBrk As Long: lastRowBrk = wsBreakup.Cells(wsBreakup.Rows.Count, brkUHID).End(xlUp).Row
        Dim brkLastCol As Long: brkLastCol = wsBreakup.Cells(1, wsBreakup.Columns.Count).End(xlToLeft).Column
        Dim brkArr As Variant
        brkArr = wsBreakup.Range(wsBreakup.Cells(1, 1), wsBreakup.Cells(lastRowBrk, brkLastCol)).Value
        Dim bi As Long
        For bi = 2 To lastRowBrk
            Dim brkKey As String
            brkKey = Trim(CStr(brkArr(bi, brkUHID))) & "|" & Trim(CStr(brkArr(bi, brkInv)))
            If brkKey <> "|" And Not dictSurgDoc.exists(brkKey) Then
                dictSurgDoc(brkKey) = Trim(CStr(brkArr(bi, brkSurgDr)))
            End If
        Next bi
    End If
    Dim dictConsult As Object: Set dictConsult = CreateObject("Scripting.Dictionary"): dictConsult.CompareMode = 1
    For i = 2 To lastRowF
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) = SVC_CONSULTATIONS Then
            cbk = Trim(CStr(fcData(i, FC_UHID))) & "|" & Trim(CStr(fcData(i, FC_BILLNO)))
            If Not BillPassesFilter(Trim(CStr(fcData(i, FC_BILLNO)))) Then GoTo NextConsultRow2
            If Not dictBillAmts.exists(cbk) Then GoTo NextConsultRow2
            Dim cDoc2 As String: cDoc2 = Trim(CStr(fcData(i, FC_PERFDOC)))
            If UCase(cDoc2) = "DR.RMO" Or UCase(cDoc2) = "RMO" Or _
               UCase(cDoc2) = "DR.CASUALTY DOCTOR" Or UCase(cDoc2) = "CASUALTY DOCTOR" Then GoTo NextConsultRow2
            Dim cAmt As Double: cAmt = val(fcData(i, FC_NETAMT))
            If cAmt <= 0 Then GoTo NextConsultRow2
            Dim cName As String: cName = StripNamePrefix(Trim(CStr(fcData(i, FC_ITEMNAME))))
            Dim cSumRow As Long: cSumRow = IIf(dictSumRow.exists(cbk), CLng(dictSumRow(cbk)), 0)
            Dim cNetAmt As Double: cNetAmt = 0: Dim cLOS As Variant: cLOS = "": Dim cComp As String: cComp = "": Dim cSurgLvl As String: cSurgLvl = ""
            If cSumRow > 0 Then
                cNetAmt = val(fcData(cSumRow, FC_NETAMT))
                cLOS = val(fcData(cSumRow, FC_LOS))
                cComp = FirstWord(CStr(fcData(cSumRow, FC_COMP)))
                cSurgLvl = CStr(fcData(cSumRow, FC_SURGERYLEVEL))
            End If
            Dim cRow(14) As Variant
            cRow(0) = Trim(CStr(fcData(i, FC_UHID))): cRow(1) = Trim(CStr(fcData(i, FC_BILLNO))): cRow(13) = fcData(i, FC_IPNO)   'IPNo
            cRow(14) = IIf(dictSurgDoc.exists(cbk), dictSurgDoc(cbk), "")  'Surgeon Doctor
            cRow(2) = fcData(i, FC_DISCHARGE): cRow(3) = fcData(i, FC_PATNAME)
            cRow(4) = cName: cRow(5) = Trim(CStr(fcData(i, FC_ADMDOC))): cRow(6) = IIf(dictSurgName.exists(cbk), dictSurgName(cbk), "")
            cRow(7) = cAmt: cRow(8) = cNetAmt: cRow(9) = cLOS: cRow(10) = cComp
            If cSumRow > 0 Then cRow(11) = fcData(cSumRow, FC_BEDTYPE) Else cRow(11) = ""
            cRow(12) = cSurgLvl
            If Not dictConsult.exists(cName) Then
                Dim newCC As Collection
                Set newCC = New Collection
                dictConsult.Add cName, newCC
            End If
            dictConsult(cName).Add cRow
        End If
NextConsultRow2:
    Next i
    Dim cKey As Variant, cCol As Collection, cr As Variant, cSrNo As Long
    cSrNo = 1
    For Each cKey In dictConsult.Keys
        Set cCol = dictConsult(cKey): Dim cTS As Long: cTS = writeRow
        Dim cBkt(1) As Collection: Dim cB As Long
        For cB = 0 To 1: Set cBkt(cB) = New Collection: Next cB
        For Each cr In cCol: cBkt(GetHighlightBucket(CStr(cr(1)), CStr(cr(10)))).Add cr: Next cr
        For cB = 0 To 1
            For Each cr In cBkt(cB)
                wsSP.Cells(writeRow, 1).Value = cSrNo
                wsSP.Cells(writeRow, 2).Value = cr(0): wsSP.Cells(writeRow, 3).Value = cr(13): wsSP.Cells(writeRow, 4).Value = cr(1): wsSP.Cells(writeRow, 5).Value = cr(2): wsSP.Cells(writeRow, 6).Value = cr(3)
                wsSP.Cells(writeRow, 7).Value = cr(4)   ' G = Performing Doctor
                wsSP.Cells(writeRow, 8).Value = cr(14)  ' H = Surgeon Doctor (Breakup col O)
                wsSP.Cells(writeRow, 9).Value = cr(5)   ' I = Admitting Doctor
                wsSP.Cells(writeRow, 10).Value = cr(6)  ' J = Surgery Name
                wsSP.Cells(writeRow, 11).Value = Round(val(cr(7)), 0)  ' K = System Doc Share
                wsSP.Cells(writeRow, 12).Value = Round(val(cr(7)), 0): wsSP.Cells(writeRow, 12).Font.Italic = True  ' L = Final Payout
                wsSP.Cells(writeRow, 13).Value = ""  ' M = Net Amount (written below from dictIPNet)
                wsSP.Cells(writeRow, 14).Value = ""  ' N = Discount
                wsSP.Cells(writeRow, 15).Value = ""  ' O = Gross Amount
                wsSP.Cells(writeRow, 16).Value = cr(11): wsSP.Cells(writeRow, 17).Value = cr(12): wsSP.Cells(writeRow, 18).Value = cr(9): wsSP.Cells(writeRow, 19).Value = cr(10)
                wsSP.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy": wsSP.Cells(writeRow, 11).NumberFormat = "#,##0": wsSP.Cells(writeRow, 12).NumberFormat = "#,##0": wsSP.Cells(writeRow, 13).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsSP, writeRow, CStr(cr(1)), CStr(cr(10)), 19, cr(9))
                If IsNumeric(cr(9)) Then
                    If CDbl(cr(9)) <= 1 Then wsSP.Cells(writeRow, 18).Font.Bold = True
                End If
                If dictIPNet_C.exists(CStr(cr(0)) & "|" & CStr(cr(1))) Then _
                    wsSP.Cells(writeRow, 13).Value = dictIPNet_C(CStr(cr(0)) & "|" & CStr(cr(1)))
                If dictIPDiscount_C.exists(CStr(cr(0)) & "|" & CStr(cr(1))) Then _
                    wsSP.Cells(writeRow, 14).Value = dictIPDiscount_C(CStr(cr(0)) & "|" & CStr(cr(1)))
                If dictIPGross_C.exists(CStr(cr(0)) & "|" & CStr(cr(1))) Then _
                    wsSP.Cells(writeRow, 15).Value = dictIPGross_C(CStr(cr(0)) & "|" & CStr(cr(1)))
                wsSP.Cells(writeRow, 12).Interior.ColorIndex = xlColorIndexNone: wsSP.Cells(writeRow, 20).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: cSrNo = cSrNo + 1
            Next cr
        Next cB
    Next cKey
    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsSP.Delete
        Application.DisplayAlerts = True
        GoTo ConsultCleanup
    End If

    Call ApplyBorders(wsSP, 3, writeRow - 1, 20)
    Call ApplyThickOutsideBorder(wsSP, 1, writeRow - 1, 11, 12)
    Call ApplyStdColWidths(wsSP, 20, 11)
    wsSP.Cells(1, 1).Select: wsSP.Activate
ConsultCleanup:
    Application.Calculation = xlCalculationAutomatic: Application.ScreenUpdating = True: Application.EnableEvents = True
End Sub
' =====================================================
' BUILTUP PROCEDURES
' =====================================================
Sub CreateBuiltupProcedures()
    Dim wsF As Worksheet, wsSP As Worksheet, lastRowF As Long, i As Long
    Application.ScreenUpdating = False: Application.EnableEvents = False: Application.Calculation = xlCalculationManual
    On Error Resume Next: Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN): On Error GoTo 0
    If wsF Is Nothing Then MsgBox "FinalClean not found.", vbExclamation, "Builtup Procedures": GoTo ProcCleanup
    On Error Resume Next: Application.DisplayAlerts = False: ThisWorkbook.Sheets(SHEET_BLDUP_PROC).Delete: Application.DisplayAlerts = True: On Error GoTo 0
    Set wsSP = GetTargetWB().Sheets.Add: wsSP.name = SHEET_BLDUP_PROC
    wsSP.Tab.Color = GetCurrentTabColor(SHEET_BLDUP_PROC)
    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row
    Dim fcData As Variant: fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value
    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict
    Dim dictSPBills As Object: Set dictSPBills = CreateObject("Scripting.Dictionary"): dictSPBills.CompareMode = 1
    Dim cK As Variant
    For Each cK In dictClass.Keys
        If CStr(dictClass(cK)) = BCLASS_SP Then dictSPBills(CStr(cK)) = True
    Next cK
    Dim dictBillAmts As Object: Set dictBillAmts = CreateObject("Scripting.Dictionary"): dictBillAmts.CompareMode = 1
    Dim spSumRowDict As Object: Set spSumRowDict = BuildSumRowDict(fcData, lastRowF)
    Dim spAllElseSvcs As Variant: spAllElseSvcs = GetAllElseServices()
    Dim spBkVar As Variant: For Each spBkVar In dictSPBills.Keys: Dim spPts As Variant: spPts = Split(CStr(spBkVar), "|"): dictBillAmts(CStr(spBkVar)) = ComputeBillAmounts(fcData, spSumRowDict, spAllElseSvcs, CStr(spPts(0)), CStr(spPts(1))): Next spBkVar
    Dim dictSumRow As Object: Set dictSumRow = CreateObject("Scripting.Dictionary"): dictSumRow.CompareMode = 1
    Dim preScanI As Long
    For preScanI = 2 To lastRowF
        Dim psBk As String: psBk = Trim(CStr(fcData(preScanI, FC_UHID))) & "|" & Trim(CStr(fcData(preScanI, FC_BILLNO)))
        If psBk <> "|" And Trim(CStr(fcData(preScanI, FC_SVCNAME))) = "" And Trim(CStr(fcData(preScanI, FC_UHID))) <> "" Then
            If Not dictSumRow.exists(psBk) Then dictSumRow(psBk) = preScanI
        End If
    Next preScanI

    ' Build IP Bill Discount dictionary
    Dim dictIPDiscount_P As Object: Set dictIPDiscount_P = BuildIPDiscountDict()
    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsSP, writeRow, GetCurrentHeaders(SHEET_BLDUP_PROC))

    ' Build IP Bill Gross Amount and Net Amount dictionaries
    Dim dictIPGross_P As Object: Set dictIPGross_P = BuildIPGrossDict()
    Dim dictIPNet_P   As Object: Set dictIPNet_P = BuildIPNetAmountDict()
    wsSP.Activate: wsSP.Rows(2).Select: ActiveWindow.FreezePanes = True: wsSP.Cells(1, 1).Select
    Dim dictSPProcDocs As Object: Set dictSPProcDocs = CreateObject("Scripting.Dictionary"): dictSPProcDocs.CompareMode = 1
    For i = 2 To lastRowF
        Dim spprU As String: spprU = Trim(CStr(fcData(i, FC_UHID))): If spprU = "" Then GoTo NextSPProcRow2
        Dim spprB As String: spprB = Trim(CStr(fcData(i, FC_BILLNO)))
        If Not BillPassesFilter(spprB) Then GoTo NextSPProcRow2
        Dim spprBk As String: spprBk = spprU & "|" & spprB
        If Not dictBillAmts.exists(spprBk) Then GoTo NextSPProcRow2
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) <> SVC_PROCEDURE_CHARGES Then GoTo NextSPProcRow2
        Dim spprDoc As String: spprDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
        If UCase(spprDoc) = "INHOUSE" Or UCase(spprDoc) = "SVH DOCTOR" Or UCase(spprDoc) = "CASUALTY DOCTOR" Or UCase(spprDoc) = "RMO" Then GoTo NextSPProcRow2
        If Trim(UCase(CStr(fcData(i, FC_ITEMNAME)))) = ITEM_HOSPITAL_PKG Then GoTo NextSPProcRow2
        Dim spprAmt As Double: spprAmt = val(fcData(i, FC_NETAMT)): If spprAmt = 0 Then GoTo NextSPProcRow2
        Dim spprSumRow As Long: spprSumRow = IIf(dictSumRow.exists(spprBk), CLng(dictSumRow(spprBk)), 0)
        Dim spprNetAmt As Double: spprNetAmt = 0: Dim spprLOS As Variant: spprLOS = "": Dim spprComp As String: spprComp = "": Dim spprSurgLvl As String: spprSurgLvl = ""
        If spprSumRow > 0 Then
            spprNetAmt = val(fcData(spprSumRow, FC_NETAMT))
            spprLOS = val(fcData(spprSumRow, FC_LOS))
            spprComp = FirstWord(CStr(fcData(spprSumRow, FC_COMP)))
            spprSurgLvl = CStr(fcData(spprSumRow, FC_SURGERYLEVEL))
        End If
        Dim spprRow(13) As Variant
        spprRow(0) = spprU: spprRow(1) = spprB: spprRow(13) = fcData(i, FC_IPNO)   'IPNo
        spprRow(2) = fcData(i, FC_DISCHARGE): spprRow(3) = fcData(i, FC_PATNAME)
        spprRow(4) = spprDoc: spprRow(5) = Trim(CStr(fcData(i, FC_ADMDOC))): spprRow(6) = Trim(CStr(fcData(i, FC_ITEMNAME)))
        spprRow(7) = spprAmt: spprRow(8) = spprNetAmt: spprRow(9) = spprLOS: spprRow(10) = spprComp
        If spprSumRow > 0 Then spprRow(11) = fcData(spprSumRow, FC_BEDTYPE) Else spprRow(11) = ""
        spprRow(12) = spprSurgLvl
        If Not dictSPProcDocs.exists(spprDoc) Then
            Dim newSPProcCol As Collection
            Set newSPProcCol = New Collection
            dictSPProcDocs.Add spprDoc, newSPProcCol
        End If
        dictSPProcDocs(spprDoc).Add spprRow
NextSPProcRow2:
    Next i
    Dim spProcDocKey As Variant, spProcDCol As Collection, spProcRd As Variant, spProcSrNo As Long
    spProcSrNo = 1
    For Each spProcDocKey In dictSPProcDocs.Keys
        Set spProcDCol = dictSPProcDocs(spProcDocKey): Dim spProcTS As Long: spProcTS = writeRow
        Dim prBkt(1) As Collection: Dim prB As Long: For prB = 0 To 1: Set prBkt(prB) = New Collection: Next prB
        For Each spProcRd In spProcDCol: prBkt(GetHighlightBucket(CStr(spProcRd(1)), CStr(spProcRd(10)))).Add spProcRd: Next spProcRd
        For prB = 0 To 1
            For Each spProcRd In prBkt(prB)
                wsSP.Cells(writeRow, 1).Value = spProcSrNo
                wsSP.Cells(writeRow, 2).Value = spProcRd(0): wsSP.Cells(writeRow, 3).Value = spProcRd(13): wsSP.Cells(writeRow, 4).Value = spProcRd(1): wsSP.Cells(writeRow, 5).Value = spProcRd(2): wsSP.Cells(writeRow, 6).Value = spProcRd(3)
                wsSP.Cells(writeRow, 7).Value = spProcRd(4): wsSP.Cells(writeRow, 8).Value = spProcRd(5): wsSP.Cells(writeRow, 9).Value = spProcRd(6)
                wsSP.Cells(writeRow, 10).Value = Round(val(spProcRd(7)), 0)
                wsSP.Cells(writeRow, 11).Value = Round(val(spProcRd(7)), 0): wsSP.Cells(writeRow, 11).Font.Italic = True
                wsSP.Cells(writeRow, 12).Value = ""  ' K = Net Amount (written below from dictIPNet)
                wsSP.Cells(writeRow, 13).Value = ""  ' L = Discount
                wsSP.Cells(writeRow, 14).Value = ""  ' M = Gross Amount
                wsSP.Cells(writeRow, 15).Value = spProcRd(11): wsSP.Cells(writeRow, 16).Value = spProcRd(12): wsSP.Cells(writeRow, 17).Value = spProcRd(9): wsSP.Cells(writeRow, 18).Value = spProcRd(10)
                wsSP.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy": wsSP.Cells(writeRow, 10).NumberFormat = "#,##0": wsSP.Cells(writeRow, 11).NumberFormat = "#,##0": wsSP.Cells(writeRow, 12).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsSP, writeRow, CStr(spProcRd(1)), CStr(spProcRd(10)), 18, spProcRd(9))
                If IsNumeric(spProcRd(9)) Then If CDbl(spProcRd(9)) <= 1 Then wsSP.Cells(writeRow, 17).Font.Bold = True
                If dictIPNet_P.exists(CStr(spProcRd(0)) & "|" & CStr(spProcRd(1))) Then _
                    wsSP.Cells(writeRow, 12).Value = dictIPNet_P(CStr(spProcRd(0)) & "|" & CStr(spProcRd(1)))
                If dictIPDiscount_P.exists(CStr(spProcRd(0)) & "|" & CStr(spProcRd(1))) Then _
                    wsSP.Cells(writeRow, 13).Value = dictIPDiscount_P(CStr(spProcRd(0)) & "|" & CStr(spProcRd(1)))
                If dictIPGross_P.exists(CStr(spProcRd(0)) & "|" & CStr(spProcRd(1))) Then _
                    wsSP.Cells(writeRow, 14).Value = dictIPGross_P(CStr(spProcRd(0)) & "|" & CStr(spProcRd(1)))
                wsSP.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone: wsSP.Cells(writeRow, 19).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: spProcSrNo = spProcSrNo + 1
            Next spProcRd
        Next prB
    Next spProcDocKey
    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsSP.Delete
        Application.DisplayAlerts = True
        GoTo ProcCleanup
    End If

    Call ApplyBorders(wsSP, 3, writeRow - 1, 19)
    Call ApplyThickOutsideBorder(wsSP, 1, writeRow - 1, 10, 11)
    Call ApplyStdColWidths(wsSP, 19, 10)
    wsSP.Cells(1, 1).Select: wsSP.Activate
ProcCleanup:
    Application.Calculation = xlCalculationAutomatic: Application.ScreenUpdating = True: Application.EnableEvents = True
End Sub
' =====================================================
' BUILTUP ANAESTHETISTS
' =====================================================
Sub CreateBuiltupAnaesthetists()
    Dim wsF As Worksheet, wsSP As Worksheet, lastRowF As Long, i As Long
    Application.ScreenUpdating = False: Application.EnableEvents = False: Application.Calculation = xlCalculationManual
    On Error Resume Next: Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN): On Error GoTo 0
    If wsF Is Nothing Then MsgBox "FinalClean not found.", vbExclamation, "Builtup Anaesthetists": GoTo AnaCleanup
    On Error Resume Next: Application.DisplayAlerts = False: ThisWorkbook.Sheets(SHEET_BLDUP_ANA).Delete: Application.DisplayAlerts = True: On Error GoTo 0
    Set wsSP = GetTargetWB().Sheets.Add: wsSP.name = SHEET_BLDUP_ANA
    wsSP.Tab.Color = GetCurrentTabColor(SHEET_BLDUP_ANA)
    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row
    Dim fcData As Variant: fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value
    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict
    Dim dictSPBills As Object: Set dictSPBills = CreateObject("Scripting.Dictionary"): dictSPBills.CompareMode = 1
    Dim cK As Variant
    For Each cK In dictClass.Keys
        If CStr(dictClass(cK)) = BCLASS_SP Then dictSPBills(CStr(cK)) = True
    Next cK
    Dim dictBillAmts As Object: Set dictBillAmts = CreateObject("Scripting.Dictionary"): dictBillAmts.CompareMode = 1
    Dim spSumRowDict As Object: Set spSumRowDict = BuildSumRowDict(fcData, lastRowF)
    Dim spAllElseSvcs As Variant: spAllElseSvcs = GetAllElseServices()
    Dim spBkVar As Variant: For Each spBkVar In dictSPBills.Keys: Dim spPts As Variant: spPts = Split(CStr(spBkVar), "|"): dictBillAmts(CStr(spBkVar)) = ComputeBillAmounts(fcData, spSumRowDict, spAllElseSvcs, CStr(spPts(0)), CStr(spPts(1))): Next spBkVar
    Dim dictSumRow As Object: Set dictSumRow = CreateObject("Scripting.Dictionary"): dictSumRow.CompareMode = 1
    Dim preScanI As Long
    For preScanI = 2 To lastRowF
        Dim psBk As String: psBk = Trim(CStr(fcData(preScanI, FC_UHID))) & "|" & Trim(CStr(fcData(preScanI, FC_BILLNO)))
        If psBk <> "|" And Trim(CStr(fcData(preScanI, FC_SVCNAME))) = "" And Trim(CStr(fcData(preScanI, FC_UHID))) <> "" Then
            If Not dictSumRow.exists(psBk) Then dictSumRow(psBk) = preScanI
        End If
    Next preScanI
    Dim writeRow As Long: writeRow = 1

    ' Build IP Bill Discount dictionary
    Dim dictIPDiscount_AN As Object: Set dictIPDiscount_AN = BuildIPDiscountDict()
    Call WriteColHeaders(wsSP, writeRow, GetCurrentHeaders(SHEET_BLDUP_ANA))

    ' Build IP Bill Gross Amount and Net Amount dictionaries
    Dim dictIPGross_AN As Object: Set dictIPGross_AN = BuildIPGrossDict()
    Dim dictIPNet_AN   As Object: Set dictIPNet_AN = BuildIPNetAmountDict()
    wsSP.Activate: wsSP.Rows(2).Select: ActiveWindow.FreezePanes = True: wsSP.Cells(1, 1).Select
    Dim dictAna As Object: Set dictAna = CreateObject("Scripting.Dictionary"): dictAna.CompareMode = 1
    For i = 2 To lastRowF
        Dim anaSvc As String: anaSvc = Trim(UCase(CStr(fcData(i, FC_SVCNAME))))
        If anaSvc = SVC_ANESTHESIA Or anaSvc = SVC_ANAESTHETIST_FEE Then
            Dim anaAmt As Double: anaAmt = val(fcData(i, FC_NETAMT))
            If anaAmt > 0 Then
                Dim anaRowB As String: anaRowB = Trim(CStr(fcData(i, FC_BILLNO)))
                If Not BillPassesFilter(anaRowB) Then GoTo NextAnaCollRow
                Dim anaBk As String: anaBk = Trim(CStr(fcData(i, FC_UHID))) & "|" & anaRowB
                If Not dictBillAmts.exists(anaBk) Then GoTo NextAnaRow2
                Dim anaDoc As String: anaDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
                If UCase(anaDoc) = "DR.RMO" Or UCase(anaDoc) = "RMO" Or _
                   UCase(anaDoc) = "DR.CASUALTY DOCTOR" Or UCase(anaDoc) = "CASUALTY DOCTOR" Then GoTo NextAnaRow2
                Dim anaSumRow As Long: anaSumRow = IIf(dictSumRow.exists(anaBk), CLng(dictSumRow(anaBk)), 0)
                Dim anaNetAmt As Double: anaNetAmt = 0: Dim anaLOS As Variant: anaLOS = "": Dim anaComp As String: anaComp = "": Dim anaSurgLvl As String: anaSurgLvl = ""
                If anaSumRow > 0 Then
                    anaNetAmt = val(fcData(anaSumRow, FC_NETAMT))
                    anaLOS = val(fcData(anaSumRow, FC_LOS))
                    anaComp = FirstWord(CStr(fcData(anaSumRow, FC_COMP)))
                    anaSurgLvl = CStr(fcData(anaSumRow, FC_SURGERYLEVEL))
                End If
                Dim anaRow(13) As Variant
                anaRow(0) = Trim(CStr(fcData(i, FC_UHID))): anaRow(1) = Trim(CStr(fcData(i, FC_BILLNO))): anaRow(13) = fcData(i, FC_IPNO)   'IPNo
                anaRow(2) = fcData(i, FC_DISCHARGE): anaRow(3) = fcData(i, FC_PATNAME)
                anaRow(4) = anaDoc: anaRow(5) = Trim(CStr(fcData(i, FC_ADMDOC))): anaRow(6) = fcData(i, FC_ITEMNAME): anaRow(7) = anaAmt: anaRow(8) = anaNetAmt: anaRow(9) = anaLOS: anaRow(10) = anaComp
                If anaSumRow > 0 Then anaRow(11) = fcData(anaSumRow, FC_BEDTYPE) Else anaRow(11) = ""
                anaRow(12) = anaSurgLvl
                If Not dictAna.exists(anaDoc) Then
                    Dim newAnaC As Collection
                    Set newAnaC = New Collection
                    dictAna.Add anaDoc, newAnaC
                End If
                dictAna(anaDoc).Add anaRow
            End If
        End If
NextAnaCollRow:
NextAnaRow2:
    Next i
    Dim anaKey As Variant, anaCol As Collection, anr As Variant, anaSrNo As Long
    anaSrNo = 1
    For Each anaKey In dictAna.Keys
        Set anaCol = dictAna(anaKey): Dim anaTS As Long: anaTS = writeRow
        Dim anBkt(1) As Collection: Dim anB As Long: For anB = 0 To 1: Set anBkt(anB) = New Collection: Next anB
        For Each anr In anaCol: anBkt(GetHighlightBucket(CStr(anr(1)), CStr(anr(10)))).Add anr: Next anr
        For anB = 0 To 1
            For Each anr In anBkt(anB)
                wsSP.Cells(writeRow, 1).Value = anaSrNo
                wsSP.Cells(writeRow, 2).Value = anr(0): wsSP.Cells(writeRow, 3).Value = anr(13): wsSP.Cells(writeRow, 4).Value = anr(1): wsSP.Cells(writeRow, 5).Value = anr(2): wsSP.Cells(writeRow, 6).Value = anr(3)
                wsSP.Cells(writeRow, 7).Value = anr(4): wsSP.Cells(writeRow, 8).Value = anr(5): wsSP.Cells(writeRow, 9).Value = anr(6)
                wsSP.Cells(writeRow, 10).Value = Round(val(anr(7)), 0)
                wsSP.Cells(writeRow, 11).Value = Round(val(anr(7)), 0): wsSP.Cells(writeRow, 11).Font.Italic = True
                wsSP.Cells(writeRow, 12).Value = ""  ' K = Net Amount (written below from dictIPNet)
                wsSP.Cells(writeRow, 13).Value = ""  ' L = Discount
                wsSP.Cells(writeRow, 14).Value = ""  ' M = Gross Amount
                wsSP.Cells(writeRow, 15).Value = anr(11): wsSP.Cells(writeRow, 16).Value = anr(12): wsSP.Cells(writeRow, 17).Value = anr(9): wsSP.Cells(writeRow, 18).Value = anr(10)
                wsSP.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy": wsSP.Cells(writeRow, 10).NumberFormat = "#,##0": wsSP.Cells(writeRow, 11).NumberFormat = "#,##0": wsSP.Cells(writeRow, 12).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsSP, writeRow, CStr(anr(1)), CStr(anr(10)), 18, anr(9))
                If IsNumeric(anr(9)) Then If CDbl(anr(9)) <= 1 Then wsSP.Cells(writeRow, 17).Font.Bold = True
                If dictIPNet_AN.exists(CStr(anr(0)) & "|" & CStr(anr(1))) Then _
                    wsSP.Cells(writeRow, 12).Value = dictIPNet_AN(CStr(anr(0)) & "|" & CStr(anr(1)))
                If dictIPDiscount_AN.exists(CStr(anr(0)) & "|" & CStr(anr(1))) Then _
                    wsSP.Cells(writeRow, 13).Value = dictIPDiscount_AN(CStr(anr(0)) & "|" & CStr(anr(1)))
                If dictIPGross_AN.exists(CStr(anr(0)) & "|" & CStr(anr(1))) Then _
                    wsSP.Cells(writeRow, 14).Value = dictIPGross_AN(CStr(anr(0)) & "|" & CStr(anr(1)))
                wsSP.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone: wsSP.Cells(writeRow, 19).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: anaSrNo = anaSrNo + 1
            Next anr
        Next anB
    Next anaKey
    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsSP.Delete
        Application.DisplayAlerts = True
        GoTo AnaCleanup
    End If

    Call ApplyBorders(wsSP, 3, writeRow - 1, 19)
    Call ApplyThickOutsideBorder(wsSP, 1, writeRow - 1, 10, 11)
    Call ApplyStdColWidths(wsSP, 19, 10)
    wsSP.Cells(1, 1).Select: wsSP.Activate
AnaCleanup:
    Application.Calculation = xlCalculationAutomatic: Application.ScreenUpdating = True: Application.EnableEvents = True
End Sub

' =====================================================
' EQUIPMENT SHEET (Borse)
' Rows: all ServiceName = INSTRUMENT/EQUIPMENT or EQUIPMENT CHARGES (no ItemName filter)
' =====================================================
Sub CreateBorseEquipmentSheet()
    If UCase(GetCurrentHospitalSystem()) <> UCase(SYS_BORSE) Then Exit Sub

    Dim wsF As Worksheet, wsEq As Worksheet
    Dim lastRowF As Long, i As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        If Not bSilentMode Then MsgBox "FinalClean sheet not found. Please run All Modules first.", vbExclamation, SHEET_EQUIPMENT
        GoTo BorseEqCleanup
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_EQUIPMENT).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsEq = GetTargetWB().Sheets.Add(After:=GetTargetWB().Sheets(GetTargetWB().Sheets.Count))
    wsEq.Name = SHEET_EQUIPMENT
    wsEq.Tab.Color = GetSheetTabColor(GetCurrentHospitalSystem(), SHEET_EQUIPMENT)

    Dim EQ_COLS As Long: EQ_COLS = 15

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row

    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    Dim dictSumRows As Object
    Set dictSumRows = BuildSumRowDict(fcData, lastRowF)

    Dim dictEq As Object: Set dictEq = CreateObject("Scripting.Dictionary"): dictEq.CompareMode = 1

    For i = 2 To lastRowF
        Dim beqSvc    As String: beqSvc    = UCase(Trim(CStr(fcData(i, FC_SVCNAME))))
        Dim beqItem   As String: beqItem   = Trim(CStr(fcData(i, FC_ITEMNAME)))

        Dim beqMatch As Boolean: beqMatch = False
        If beqSvc = "INSTRUMENT/EQUIPMENT" Or beqSvc = "EQUIPMENT CHARGES" Then beqMatch = True

        If Not beqMatch Then GoTo NextBorseEqRow

        Dim beqU      As String:  beqU      = Trim(CStr(fcData(i, FC_UHID)))
        Dim beqB      As String:  beqB      = Trim(CStr(fcData(i, FC_BILLNO)))
        Dim beqRowAmt As Double:  beqRowAmt = val(fcData(i, FC_NETAMT))
        If beqU = "" Then GoTo NextBorseEqRow
        If Not BillPassesFilter(beqB) Then GoTo NextBorseEqRow

        Dim beqBk     As String:  beqBk     = beqU & "|" & beqB
        Dim beqNetAmt As Double:  beqNetAmt = 0
        Dim beqLOS    As Variant: beqLOS    = ""
        Dim beqComp   As String:  beqComp   = ""
        Dim beqBedTyp As String:  beqBedTyp = ""
        If dictSumRows.exists(beqBk) Then
            Dim beqSR As Long: beqSR = CLng(dictSumRows(beqBk))
            beqNetAmt = val(fcData(beqSR, FC_NETAMT))
            beqLOS    = val(fcData(beqSR, FC_LOS))
            beqComp   = FirstWord(CStr(fcData(beqSR, FC_COMP)))
            beqBedTyp = CStr(fcData(beqSR, FC_BEDTYPE))
        End If

        Dim beqDoc As String: beqDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
        If beqDoc = "" Then beqDoc = "(No Doctor)"

        Dim beqRow(12) As Variant
        beqRow(0)  = beqU
        beqRow(1)  = beqB
        beqRow(2)  = Trim(CStr(fcData(i, FC_IPNO)))
        beqRow(3)  = fcData(i, FC_DISCHARGE)
        beqRow(4)  = fcData(i, FC_PATNAME)
        beqRow(5)  = beqDoc
        beqRow(6)  = Trim(CStr(fcData(i, FC_ADMDOC)))
        beqRow(7)  = beqItem
        beqRow(8)  = beqNetAmt
        beqRow(9)  = beqBedTyp
        beqRow(10) = beqLOS
        beqRow(11) = beqComp
        beqRow(12) = beqRowAmt

        If Not dictEq.exists(beqDoc) Then
            Dim newBeqCol As Collection: Set newBeqCol = New Collection
            dictEq.Add beqDoc, newBeqCol
        End If
        dictEq(beqDoc).Add beqRow

NextBorseEqRow:
    Next i

    Dim beqHdr As Variant
    beqHdr = GetSheetHeaders(GetCurrentHospitalSystem(), SHEET_EQUIPMENT)
    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsEq, writeRow, beqHdr)

    wsEq.Activate
    wsEq.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsEq.Cells(1, 1).Select

    Dim totalEqRows As Long: totalEqRows = 0
    Dim beqSrNo As Long: beqSrNo = 1

    Dim beDocKey As Variant, beDocCol As Collection, beRd As Variant
    For Each beDocKey In dictEq.Keys
        Set beDocCol = dictEq(beDocKey)

        Dim beBkt(1) As Collection
        Dim beBktI As Long
        For beBktI = 0 To 1: Set beBkt(beBktI) = New Collection: Next beBktI
        For Each beRd In beDocCol
            beBkt(GetHighlightBucket(CStr(beRd(1)), CStr(beRd(11)))).Add beRd
        Next beRd

        For beBktI = 0 To 1
            For Each beRd In beBkt(beBktI)
                wsEq.Cells(writeRow, 1).Value  = beqSrNo
                wsEq.Cells(writeRow, 2).Value  = beRd(0)   ' UHID
                wsEq.Cells(writeRow, 3).Value  = beRd(2)   ' IPNo
                wsEq.Cells(writeRow, 4).Value  = beRd(1)   ' Bill No
                wsEq.Cells(writeRow, 5).Value  = beRd(3)   ' Discharge Date
                wsEq.Cells(writeRow, 6).Value  = beRd(4)   ' Patient Name
                wsEq.Cells(writeRow, 7).Value  = beRd(5)   ' Performing Doctor
                wsEq.Cells(writeRow, 8).Value  = beRd(6)   ' Admitting Doctor
                wsEq.Cells(writeRow, 9).Value  = beRd(7)   ' ItemName
                wsEq.Cells(writeRow, 10).Value = Round(beRd(12), 0)
                wsEq.Cells(writeRow, 11).Value = Round(beRd(12), 0)
                wsEq.Cells(writeRow, 11).Font.Italic = True
                wsEq.Cells(writeRow, 10).NumberFormat = "#,##0"
                wsEq.Cells(writeRow, 11).NumberFormat = "#,##0"
                wsEq.Cells(writeRow, 12).Value = Round(beRd(8), 0)  ' Net Amount
                wsEq.Cells(writeRow, 13).Value = beRd(9)   ' BedType
                wsEq.Cells(writeRow, 14).Value = beRd(10)  ' LOS
                wsEq.Cells(writeRow, 15).Value = beRd(11)  ' Company Name
                wsEq.Cells(writeRow, 5).NumberFormat  = "dd-mmm-yyyy"
                wsEq.Cells(writeRow, 12).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsEq, writeRow, CStr(beRd(1)), CStr(beRd(11)), EQ_COLS, beRd(10))
                wsEq.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone
                If IsNumeric(beRd(10)) Then If CDbl(beRd(10)) <= 1 Then wsEq.Cells(writeRow, 14).Font.Bold = True
                writeRow = writeRow + 1: beqSrNo = beqSrNo + 1: totalEqRows = totalEqRows + 1
            Next beRd
        Next beBktI
    Next beDocKey

    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsEq.Delete
        Application.DisplayAlerts = True
        GoTo BorseEqCleanup
    End If

    Call ApplyBorders(wsEq, 2, writeRow - 1, EQ_COLS)
    Call ApplyThickOutsideBorder(wsEq, 1, writeRow - 1, 10, 11)
    Call ApplyStdColWidths(wsEq, EQ_COLS, 10)
    wsEq.Cells(1, 1).Select
    wsEq.Activate

BorseEqCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    If Not bSilentMode Then MsgBox "Equipment sheet created! " & totalEqRows & " row(s).", vbInformation, SHEET_EQUIPMENT
End Sub

' =====================================================
' EQUIPMENT SHEET (Aundh only)
' Rows: Instrument/Equipment + Robotics, or Equipment Charges + Instrument Charges
' Cols 10-11 (System/Final Doc Share) are blank with thick border
' Net Amount = orange summary row net for UHID+BillNo
' =====================================================
Sub CreateEquipmentSheet()
    If Not IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_EQUIPMENT) Then Exit Sub

    Dim wsF As Worksheet, wsEq As Worksheet
    Dim lastRowF As Long, i As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found. Please run All Modules first.", vbExclamation, SHEET_EQUIPMENT
        GoTo EqCleanup
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_EQUIPMENT).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsEq = GetTargetWB().Sheets.Add
    wsEq.Name = SHEET_EQUIPMENT
    wsEq.Tab.Color = GetSheetTabColor(GetCurrentHospitalSystem(), SHEET_EQUIPMENT)

    Dim EQ_COLS As Long: EQ_COLS = 15

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row

    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    Dim dictSumRows As Object
    Set dictSumRows = BuildSumRowDict(fcData, lastRowF)

    ' Collect matching rows grouped by Performing Doctor
    Dim dictEq As Object: Set dictEq = CreateObject("Scripting.Dictionary"): dictEq.CompareMode = 1

    For i = 2 To lastRowF
        Dim eqSvc    As String: eqSvc    = UCase(Trim(CStr(fcData(i, FC_SVCNAME))))
        Dim eqItem   As String: eqItem   = Trim(CStr(fcData(i, FC_ITEMNAME)))
        Dim eqItemUp As String: eqItemUp = UCase(eqItem)

        Dim eqMatch As Boolean: eqMatch = False
        If eqSvc = "INSTRUMENT/EQUIPMENT" Then
            If InStr(eqItemUp, "ROBOTICS CHARGES") > 0 Or InStr(eqItemUp, "ROBOTIC SYSTEM CHARGES") > 0 Then eqMatch = True
        End If
        If eqSvc = "EQUIPMENT CHARGES" And eqItemUp = "INSTRUMENT CHARGES" Then eqMatch = True

        If Not eqMatch Then GoTo NextEqRow

        Dim eqU      As String:  eqU      = Trim(CStr(fcData(i, FC_UHID)))
        Dim eqB      As String:  eqB      = Trim(CStr(fcData(i, FC_BILLNO)))
        Dim eqRowAmt As Double:  eqRowAmt = val(fcData(i, FC_NETAMT))  ' line-item amount
        If eqU = "" Then GoTo NextEqRow
        If Not BillPassesFilter(eqB) Then GoTo NextEqRow

        Dim eqBk     As String:  eqBk     = eqU & "|" & eqB
        Dim eqNetAmt As Double:  eqNetAmt = 0
        Dim eqLOS    As Variant: eqLOS    = ""
        Dim eqComp   As String:  eqComp   = ""
        Dim eqBedTyp As String:  eqBedTyp = ""
        If dictSumRows.exists(eqBk) Then
            Dim eqSR As Long: eqSR = CLng(dictSumRows(eqBk))
            eqNetAmt = val(fcData(eqSR, FC_NETAMT))
            eqLOS    = val(fcData(eqSR, FC_LOS))
            eqComp   = FirstWord(CStr(fcData(eqSR, FC_COMP)))
            eqBedTyp = CStr(fcData(eqSR, FC_BEDTYPE))
        End If

        Dim eqDoc As String: eqDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
        If eqDoc = "" Then eqDoc = "(No Doctor)"

        Dim eqRow(12) As Variant
        eqRow(0)  = eqU
        eqRow(1)  = eqB
        eqRow(2)  = Trim(CStr(fcData(i, FC_IPNO)))
        eqRow(3)  = fcData(i, FC_DISCHARGE)
        eqRow(4)  = fcData(i, FC_PATNAME)
        eqRow(5)  = eqDoc
        eqRow(6)  = Trim(CStr(fcData(i, FC_ADMDOC)))
        eqRow(7)  = eqItem
        eqRow(8)  = eqNetAmt
        eqRow(9)  = eqBedTyp
        eqRow(10) = eqLOS
        eqRow(11) = eqComp
        eqRow(12) = eqRowAmt  ' line-item net amount → col J

        If Not dictEq.exists(eqDoc) Then
            Dim newEqCol As Collection: Set newEqCol = New Collection
            dictEq.Add eqDoc, newEqCol
        End If
        dictEq(eqDoc).Add eqRow

NextEqRow:
    Next i

    Dim eqHdr As Variant
    eqHdr = GetSheetHeaders(GetCurrentHospitalSystem(), SHEET_EQUIPMENT)
    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsEq, writeRow, eqHdr)

    wsEq.Activate
    wsEq.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsEq.Cells(1, 1).Select

    Dim totalEqRows As Long: totalEqRows = 0
    Dim eqSrNo As Long: eqSrNo = 1

    Dim eDocKey As Variant, eDocCol As Collection, eRd As Variant
    For Each eDocKey In dictEq.Keys
        Set eDocCol = dictEq(eDocKey)

        Dim eBkt(1) As Collection
        Dim eBktI As Long
        For eBktI = 0 To 1: Set eBkt(eBktI) = New Collection: Next eBktI
        For Each eRd In eDocCol
            eBkt(GetHighlightBucket(CStr(eRd(1)), CStr(eRd(11)))).Add eRd
        Next eRd

        For eBktI = 0 To 1
            For Each eRd In eBkt(eBktI)
                wsEq.Cells(writeRow, 1).Value  = eqSrNo
                wsEq.Cells(writeRow, 2).Value  = eRd(0)   ' UHID
                wsEq.Cells(writeRow, 3).Value  = eRd(2)   ' IPNo
                wsEq.Cells(writeRow, 4).Value  = eRd(1)   ' Bill No
                wsEq.Cells(writeRow, 5).Value  = eRd(3)   ' Discharge Date
                wsEq.Cells(writeRow, 6).Value  = eRd(4)   ' Patient Name
                wsEq.Cells(writeRow, 7).Value  = eRd(5)   ' Performing Doctor
                wsEq.Cells(writeRow, 8).Value  = eRd(6)   ' Admitting Doctor
                wsEq.Cells(writeRow, 9).Value  = eRd(7)   ' ItemName
                wsEq.Cells(writeRow, 10).Value = Round(eRd(12), 0) ' J = line-item net amount
                wsEq.Cells(writeRow, 11).Value = Round(eRd(12), 0) ' K = Final Payout (copy of J)
                wsEq.Cells(writeRow, 11).Font.Italic = True
                wsEq.Cells(writeRow, 10).NumberFormat = "#,##0"
                wsEq.Cells(writeRow, 11).NumberFormat = "#,##0"
                wsEq.Cells(writeRow, 12).Value = Round(eRd(8), 0)  ' Net Amount
                wsEq.Cells(writeRow, 13).Value = eRd(9)   ' BedType
                wsEq.Cells(writeRow, 14).Value = eRd(10)  ' LOS
                wsEq.Cells(writeRow, 15).Value = eRd(11)  ' Company Name
                wsEq.Cells(writeRow, 5).NumberFormat  = "dd-mmm-yyyy"
                wsEq.Cells(writeRow, 12).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsEq, writeRow, CStr(eRd(1)), CStr(eRd(11)), EQ_COLS, eRd(10))
                wsEq.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone
                If IsNumeric(eRd(10)) Then If CDbl(eRd(10)) <= 1 Then wsEq.Cells(writeRow, 14).Font.Bold = True
                writeRow = writeRow + 1: eqSrNo = eqSrNo + 1: totalEqRows = totalEqRows + 1
            Next eRd
        Next eBktI
    Next eDocKey

    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsEq.Delete
        Application.DisplayAlerts = True
        GoTo EqCleanup
    End If

    Call ApplyBorders(wsEq, 2, writeRow - 1, EQ_COLS)
    Call ApplyThickOutsideBorder(wsEq, 1, writeRow - 1, 10, 11)
    Call ApplyStdColWidths(wsEq, EQ_COLS, 10)
    wsEq.Cells(1, 1).Select
    wsEq.Activate

EqCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    If Not bSilentMode Then MsgBox "Equipment sheet created! " & totalEqRows & " row(s).", vbInformation, SHEET_EQUIPMENT
End Sub

' =====================================================
' DAILY VISIT SHEET (Aundh only)
' Rows: any ServiceName where ItemName = "DAILY VISIT CHARGES"
' Col 10 System Doc Share = line-item FC_NETAMT
' Cols 11-13: SVH Aundh, Dr Adkar, Dr Mangesh = each = Round(SysDocShare * 100/3, 0)
' Col 14 Net Amount = orange summary row net for UHID+BillNo
' =====================================================
Sub CreateDailyVisit()
    If Not IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_DAILY_VISIT) Then Exit Sub

    Dim wsF As Worksheet, wsDV As Worksheet
    Dim lastRowF As Long, i As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found. Please run All Modules first.", vbExclamation, SHEET_DAILY_VISIT
        GoTo DVCleanup
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_DAILY_VISIT).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsDV = GetTargetWB().Sheets.Add
    wsDV.Name = SHEET_DAILY_VISIT
    wsDV.Tab.Color = GetSheetTabColor(GetCurrentHospitalSystem(), SHEET_DAILY_VISIT)

    Dim DV_COLS As Long: DV_COLS = 17

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row

    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    Dim dictSumRows As Object
    Set dictSumRows = BuildSumRowDict(fcData, lastRowF)

    ' Collect rows with ItemName = "DAILY VISIT CHARGES", grouped by Performing Doctor
    Dim dictDV As Object: Set dictDV = CreateObject("Scripting.Dictionary"): dictDV.CompareMode = 1

    For i = 2 To lastRowF
        If UCase(Trim(CStr(fcData(i, FC_ITEMNAME)))) <> "DAILY VISIT CHARGES" Then GoTo NextDVRow

        Dim dvU      As String:  dvU      = Trim(CStr(fcData(i, FC_UHID)))
        Dim dvB      As String:  dvB      = Trim(CStr(fcData(i, FC_BILLNO)))
        Dim dvRowAmt As Double:  dvRowAmt = val(fcData(i, FC_NETAMT))
        If dvU = "" Then GoTo NextDVRow
        If Not BillPassesFilter(dvB) Then GoTo NextDVRow

        Dim dvBk     As String:  dvBk     = dvU & "|" & dvB
        Dim dvNetAmt As Double:  dvNetAmt = 0
        Dim dvLOS    As Variant: dvLOS    = ""
        Dim dvComp   As String:  dvComp   = ""
        Dim dvBedTyp As String:  dvBedTyp = ""
        If dictSumRows.exists(dvBk) Then
            Dim dvSR As Long: dvSR = CLng(dictSumRows(dvBk))
            dvNetAmt = val(fcData(dvSR, FC_NETAMT))
            dvLOS    = val(fcData(dvSR, FC_LOS))
            dvComp   = FirstWord(CStr(fcData(dvSR, FC_COMP)))
            dvBedTyp = CStr(fcData(dvSR, FC_BEDTYPE))
        End If

        Dim dvDoc As String: dvDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
        If dvDoc = "" Then dvDoc = "(No Doctor)"

        Dim dvRow(12) As Variant
        dvRow(0)  = dvU
        dvRow(1)  = dvB
        dvRow(2)  = Trim(CStr(fcData(i, FC_IPNO)))
        dvRow(3)  = fcData(i, FC_DISCHARGE)
        dvRow(4)  = fcData(i, FC_PATNAME)
        dvRow(5)  = dvDoc
        dvRow(6)  = Trim(CStr(fcData(i, FC_ADMDOC)))
        dvRow(7)  = Trim(CStr(fcData(i, FC_ITEMNAME)))
        dvRow(8)  = dvRowAmt  ' line-item net → System Doc Share
        dvRow(9)  = dvNetAmt  ' summary net → Net Amount col
        dvRow(10) = dvBedTyp
        dvRow(11) = dvLOS
        dvRow(12) = dvComp

        If Not dictDV.exists(dvDoc) Then
            Dim newDVCol As Collection: Set newDVCol = New Collection
            dictDV.Add dvDoc, newDVCol
        End If
        dictDV(dvDoc).Add dvRow

NextDVRow:
    Next i

    Dim dvHdr As Variant
    dvHdr = GetSheetHeaders(GetCurrentHospitalSystem(), SHEET_DAILY_VISIT)
    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsDV, writeRow, dvHdr)

    wsDV.Activate
    wsDV.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsDV.Cells(1, 1).Select

    Dim totalDVRows As Long: totalDVRows = 0
    Dim dvSrNo As Long: dvSrNo = 1

    Dim dDocKey As Variant, dDocCol As Collection, dRd As Variant
    For Each dDocKey In dictDV.Keys
        Set dDocCol = dictDV(dDocKey)

        Dim dBkt(1) As Collection
        Dim dBktI As Long
        For dBktI = 0 To 1: Set dBkt(dBktI) = New Collection: Next dBktI
        For Each dRd In dDocCol
            dBkt(GetHighlightBucket(CStr(dRd(1)), CStr(dRd(12)))).Add dRd
        Next dRd

        For dBktI = 0 To 1
            For Each dRd In dBkt(dBktI)
                Dim dvSDS As Double: dvSDS = val(dRd(8))
                wsDV.Cells(writeRow, 1).Value  = dvSrNo
                wsDV.Cells(writeRow, 2).Value  = dRd(0)   ' UHID
                wsDV.Cells(writeRow, 3).Value  = dRd(2)   ' IPNo
                wsDV.Cells(writeRow, 4).Value  = dRd(1)   ' Bill No
                wsDV.Cells(writeRow, 5).Value  = dRd(3)   ' Discharge Date
                wsDV.Cells(writeRow, 6).Value  = dRd(4)   ' Patient Name
                wsDV.Cells(writeRow, 7).Value  = dRd(5)   ' Performing Doctor
                wsDV.Cells(writeRow, 8).Value  = dRd(6)   ' Admitting Doctor
                wsDV.Cells(writeRow, 9).Value  = dRd(7)   ' ItemName
                wsDV.Cells(writeRow, 10).Value = Round(dvSDS, 0)                    ' System Doc Share
                wsDV.Cells(writeRow, 11).Value = Round(dvSDS / 3, 0)          ' SVH Aundh
                wsDV.Cells(writeRow, 12).Value = Round(dvSDS / 3, 0)          ' Dr Adkar
                wsDV.Cells(writeRow, 13).Value = Round(dvSDS / 3, 0)          ' Dr Mangesh
                wsDV.Cells(writeRow, 14).Value = Round(val(dRd(9)), 0)              ' Net Amount
                wsDV.Cells(writeRow, 15).Value = dRd(10)  ' BedType
                wsDV.Cells(writeRow, 16).Value = dRd(11)  ' LOS
                wsDV.Cells(writeRow, 17).Value = dRd(12)  ' Company Name
                wsDV.Cells(writeRow, 5).NumberFormat  = "dd-mmm-yyyy"
                wsDV.Cells(writeRow, 10).NumberFormat = "#,##0"
                wsDV.Cells(writeRow, 11).NumberFormat = "#,##0"
                wsDV.Cells(writeRow, 12).NumberFormat = "#,##0"
                wsDV.Cells(writeRow, 13).NumberFormat = "#,##0"
                wsDV.Cells(writeRow, 14).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsDV, writeRow, CStr(dRd(1)), CStr(dRd(12)), DV_COLS, dRd(11))
                If IsNumeric(dRd(11)) Then If CDbl(dRd(11)) <= 1 Then wsDV.Cells(writeRow, 16).Font.Bold = True
                writeRow = writeRow + 1: dvSrNo = dvSrNo + 1: totalDVRows = totalDVRows + 1
            Next dRd
        Next dBktI
    Next dDocKey

    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsDV.Delete
        Application.DisplayAlerts = True
        GoTo DVCleanup
    End If

    Call ApplyBorders(wsDV, 2, writeRow - 1, DV_COLS)
    Call ApplyStdColWidths(wsDV, DV_COLS, 10)
    wsDV.Cells(1, 1).Select
    wsDV.Activate

DVCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    If Not bSilentMode Then MsgBox "Daily Visit sheet created! " & totalDVRows & " row(s).", vbInformation, SHEET_DAILY_VISIT
End Sub
