Attribute VB_Name = "SpecialtySheets"
Option Explicit

Public Function GetSpecialtySheetHeaders(ByVal sheetType As String, ByVal systemName As String) As Variant
    GetSpecialtySheetHeaders = GetSheetHeaders(systemName, sheetType)
End Function

Public Function GetSpecialtySheetTabColor(ByVal sheetType As String, ByVal systemName As String) As Long
    GetSpecialtySheetTabColor = GetSheetTabColor(systemName, sheetType)
End Function

' =====================================================
' ED BILLS - CASUALTY SHEET
' =====================================================
Sub CreateEDBills()

    '''''''''''''''''''''''''''''''''''''''''''''''''''''''
    ' CASUALTY SHEET - Emergency Consultations and Procedures
    '
    ' Identifies all UHID+BillNo where BillNo starts with EWDI.
    ' For each such bill, lists every FinalClean row where:
    '   - PerformingDoctorName is NOT in the excluded list
    '     (INHOUSE, RMO, CASUALTY DOCTOR, AG-DOCTOR, SVH DOCTOR)
    '   - Row is not the orange summary row
    '   - Amount <> 0
    '
    ' Column layout (13 cols):
    '   A=Sr.No  B=UHID  C=Bill No  D=Discharge Date  E=Patient Name
    '   F=Doctor Name  G=Surgery Name (ItemName)  H=Doc Share (NetAmount)
    '   I=(blank)  J=Net Amount (bill total from orange row)
    '   K=Services (ServiceName)  L=LOS  M=Company Name (first word)
    '
    ' Formatting rules (same as Surgeon Payouts):
    '   - Row 1 = column headers (frozen)
    '   - Row 2 = section banner "Emergency Consultations and Procedures"
    '   - Highlight: Yellow=LOS<=1, Purple=LOS<=1+Corp, Blue=Corp only
    '   - Bucket sort per doctor: White -> Yellow -> Purple -> Blue
    '   - Col I(9) keeps highlight colour; Col M(13) always colourless
    '   - Col widths: E(5) G(7) K(11) = 32; all others = 12
    '''''''''''''''''''''''''''''''''''''''''''''''''''''''

    Dim wsF As Worksheet, wsC As Worksheet
    Dim lastRowF As Long, i As Long





    Dim excludeDocs As Variant
    excludeDocs = Array("INHOUSE", "RMO", "CASUALTY DOCTOR", "AG-DOCTOR", "SVH DOCTOR")

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found. Please run All Modules first.", _
               vbExclamation, "ED Bills"
        GoTo EDCleanup
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_CASUALTY).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsC = GetTargetWB().Sheets.Add
    wsC.name = SHEET_CASUALTY
    wsC.Tab.Color = GetSpecialtySheetTabColor(SHEET_CASUALTY, GetCurrentHospitalSystem())

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row

    ' Read FinalClean into array once — used by all steps below.
    Dim edFcData As Variant
    edFcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    ' =============================================
    ' STEP 1: Collect all ED bill keys and their
    ' summary row data (Net Amount, LOS, Company)
    ' =============================================
    Dim dictEDBills As Object
    Set dictEDBills = CreateObject("Scripting.Dictionary"): dictEDBills.CompareMode = 1

    For i = 2 To lastRowF
        Dim edU As String: edU = Trim(CStr(edFcData(i, FC_UHID)))
        Dim edB As String: edB = Trim(CStr(edFcData(i, FC_BILLNO)))
        If edU = "" Then GoTo NextEDScan
        If UCase(Left(edB, Len(BILLNO_ED_PREFIX))) <> BILLNO_ED_PREFIX Then GoTo NextEDScan
        If Not BillPassesFilter(edB) Then GoTo NextEDScan
        Dim edBk As String: edBk = edU & "|" & edB
        If Not dictEDBills.exists(edBk) Then dictEDBills(edBk) = True
NextEDScan:
    Next i

    ' Build summary info (Net Amount, LOS, Company, BedType) per bill from orange rows.
    ' Orange row sentinel: blank ServiceName — no Interior.Color read needed.
    Dim dictEdSummary As Object
    Set dictEdSummary = CreateObject("Scripting.Dictionary"): dictEdSummary.CompareMode = 1

    Dim sumInfo(3) As Variant   ' 0=NetAmt 1=LOS 2=Company 3=BedType
    Dim sU As String, sB As String, sBk As String
    For i = 2 To lastRowF
        If Trim(CStr(edFcData(i, FC_SVCNAME))) = "" And Trim(CStr(edFcData(i, FC_UHID))) <> "" Then
            sU = Trim(CStr(edFcData(i, FC_UHID)))
            sB = Trim(CStr(edFcData(i, FC_BILLNO)))
            sBk = sU & "|" & sB
            If dictEDBills.exists(sBk) And Not dictEdSummary.exists(sBk) Then
                sumInfo(0) = val(edFcData(i, FC_NETAMT))   ' Net Amount
                sumInfo(1) = val(edFcData(i, FC_LOS))      ' LOS
                sumInfo(2) = edFcData(i, FC_COMP)          ' Company (full)
                sumInfo(3) = edFcData(i, FC_BEDTYPE)       ' BedType
                dictEdSummary(sBk) = sumInfo
            End If
        End If
    Next i

    ' =============================================
    ' STEP 2: Collect qualifying rows per doctor
    ' Each row array:
    '   0=UHID 1=Bill 2=Discharge 3=PatName 4=DocName
    '   5=AdmDoc 6=ItemName(SurgName) 7=NetAmt(DocShare) 8=BillNetAmt
    '   9=ServiceName 10=LOS 11=CompanyName(first word) 12=BedType
    ' =============================================
    Dim dictDocs As Object
    Set dictDocs = CreateObject("Scripting.Dictionary"): dictDocs.CompareMode = 1

    For i = 2 To lastRowF
        Dim rU As String: rU = Trim(CStr(edFcData(i, FC_UHID)))
        Dim rB As String: rB = Trim(CStr(edFcData(i, FC_BILLNO)))
        If rU = "" Then GoTo NextEDRow
        If UCase(Left(rB, Len(BILLNO_ED_PREFIX))) <> BILLNO_ED_PREFIX Then GoTo NextEDRow

        ' Skip orange summary rows
        If Trim(CStr(edFcData(i, FC_SVCNAME))) = "" And Trim(CStr(edFcData(i, FC_UHID))) <> "" Then GoTo NextEDRow

        Dim rDoc As String: rDoc = Trim(CStr(edFcData(i, FC_PERFDOC)))
        ' Skip excluded doctors
        Dim isExcluded As Boolean: isExcluded = False
        Dim ex As Variant
        For Each ex In excludeDocs
            If UCase(rDoc) = UCase(CStr(ex)) Then isExcluded = True: Exit For
        Next ex
        If isExcluded Then GoTo NextEDRow

        ' Skip zero-amount rows
        Dim rAmt As Double: rAmt = val(edFcData(i, FC_NETAMT))
        If rAmt = 0 Then GoTo NextEDRow

        ' Get bill summary info
        Dim rBk As String: rBk = rU & "|" & rB
        Dim rNetAmt  As Double: rNetAmt = 0
        Dim rLOS     As Variant: rLOS = ""
        Dim rComp    As String: rComp = ""
        Dim rBedType As String: rBedType = ""
        If dictEdSummary.exists(rBk) Then
            Dim si As Variant: si = dictEdSummary(rBk)
            rNetAmt = CDbl(si(0))
            rLOS = si(1)
            rComp = FirstWord(CStr(si(2)))
            rBedType = CStr(si(3))
        End If
        Dim rAdmDoc As String: rAdmDoc = Trim(CStr(edFcData(i, FC_ADMDOC)))

        Dim rowArr(13) As Variant
        rowArr(0) = rU
        rowArr(1) = rB
        rowArr(13) = edFcData(i, FC_IPNO)             ' IPNo
        rowArr(2) = edFcData(i, FC_DISCHARGE)
        rowArr(3) = Trim(CStr(edFcData(i, FC_PATNAME)))
        rowArr(4) = rDoc
        rowArr(5) = rAdmDoc                                ' Admitting Doctor
        rowArr(6) = Trim(CStr(edFcData(i, FC_ITEMNAME)))   ' Surgery Name = ItemName
        rowArr(7) = rAmt                                    ' Doc Share = row NetAmount
        rowArr(8) = rNetAmt                                 ' Net Amount = bill total
        rowArr(9) = Trim(CStr(edFcData(i, FC_SVCNAME)))    ' Services = ServiceName
        rowArr(10) = rLOS
        rowArr(11) = rComp
        rowArr(12) = rBedType

        If Not dictDocs.exists(rDoc) Then
            Dim newCol As Collection: Set newCol = New Collection
            dictDocs.Add rDoc, newCol
        End If
        dictDocs(rDoc).Add rowArr
NextEDRow:
    Next i

    ' =============================================
    ' STEP 3: WRITE CASUALTY SHEET
    ' Row 1 = col headers (frozen)
    ' Row 2 = section banner
    ' =============================================
    Dim writeRow As Long: writeRow = 1

    ' Row 1: column headers
    Dim edHdr As Variant
    edHdr = GetSpecialtySheetHeaders(SHEET_CASUALTY, GetCurrentHospitalSystem())
    Call WriteColHeaders(wsC, writeRow, edHdr)


    ' Freeze row 1
    wsC.Activate
    wsC.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsC.Cells(writeRow, 1).Select

    ' =============================================
    ' STEP 4: Write rows grouped by doctor,
    ' sorted White -> Yellow -> Purple -> Blue
    ' =============================================
    Dim docKey As Variant, docCol As Collection, rd As Variant, srNo As Long
    srNo = 1
    For Each docKey In dictDocs.Keys
        Set docCol = dictDocs(docKey)
        Dim edTotalStart As Long: edTotalStart = writeRow

        ' Bucket sort: plain rows first, blue (Corp+CR) last
        Dim edBkt(1) As Collection
        Dim edBktI As Long
        For edBktI = 0 To 1: Set edBkt(edBktI) = New Collection: Next edBktI
        For Each rd In docCol
            edBkt(GetHighlightBucket(CStr(rd(1)), CStr(rd(11)))).Add rd
        Next rd

        For edBktI = 0 To 1
            For Each rd In edBkt(edBktI)
                wsC.Cells(writeRow, 1).Value = srNo
                wsC.Cells(writeRow, 2).Value = rd(0)    ' UHID
                wsC.Cells(writeRow, 3).Value = rd(13)   ' IPNo
                wsC.Cells(writeRow, 4).Value = rd(1)    ' Bill No
                wsC.Cells(writeRow, 5).Value = rd(2)    ' Discharge Date
                wsC.Cells(writeRow, 6).Value = rd(3)    ' Patient Name
                wsC.Cells(writeRow, 7).Value = rd(4)    ' Doctor Name
                wsC.Cells(writeRow, 8).Value = rd(5)    ' G = Admitting Doctor
                wsC.Cells(writeRow, 9).Value = rd(6)    ' H = Surgery Name (ItemName)
                wsC.Cells(writeRow, 10).Value = Round(val(rd(7)), 0)    ' I = System Doc Share (row amount)
                ' Col J(10) = Final Doc Share — copy of col I, italic, always colourless
                wsC.Cells(writeRow, 11).Value = Round(val(rd(7)), 0)
                wsC.Cells(writeRow, 11).Font.Italic = True
                wsC.Cells(writeRow, 12).Value = Round(val(rd(8)), 0)   ' K = Net Amount (bill total)
                wsC.Cells(writeRow, 13).Value = rd(12)  ' L = BedType
                wsC.Cells(writeRow, 14).Value = rd(9)   ' M = Services (ServiceName)
                wsC.Cells(writeRow, 15).Value = rd(10)  ' N = LOS
                wsC.Cells(writeRow, 16).Value = rd(11)  ' O = Company Name
                wsC.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                wsC.Cells(writeRow, 10).NumberFormat = "#,##0"
                wsC.Cells(writeRow, 11).NumberFormat = "#,##0"
                wsC.Cells(writeRow, 12).NumberFormat = "#,##0"
                ' Highlight then clear col J(10) and O(15)
                Call ApplySPRowHighlight(wsC, writeRow, CStr(rd(1)), CStr(rd(11)), ED_COLS, rd(10))
                If IsNumeric(rd(10)) Then If CDbl(rd(10)) <= 1 Then wsC.Cells(writeRow, 15).Font.Bold = True
                wsC.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone
                wsC.Cells(writeRow, 16).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: srNo = srNo + 1
            Next rd
        Next edBktI

    Next docKey

    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsC.Delete
        Application.DisplayAlerts = True
        GoTo EDCleanup
    End If

    Call ApplyBorders(wsC, 3, writeRow - 1, ED_COLS)

    ' Thick outside border over System/Final Doc Share cols I(9)-J(10)
    Call ApplyThickOutsideBorder(wsC, 1, writeRow - 1, 10, 11)

    ' Blank col J(10) on every orange summary row (no sum in that column)
    Dim edR As Long
    For edR = 3 To writeRow - 1
        If wsC.Cells(edR, 1).Interior.Color = CLR_SUMMARY Then
            wsC.Cells(edR, 10).Value = ""
            wsC.Cells(edR, 10).ClearContents
            wsC.Cells(edR, 10).Interior.ColorIndex = xlColorIndexNone
        End If
    Next edR

    Call ApplyStdColWidths(wsC, ED_COLS, 10)

    wsC.Cells(1, 1).Select
    wsC.Activate

EDCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    If Not bSilentMode Then MsgBox "ED Bills (Casualty) sheet created successfully!", vbInformation, "ED Bills"

End Sub

' =====================================================
' IVF BILLS
'
' Identifies all UHID+BillNo where at least one row
' has SubDepartmentName (Col F) = "IVF".
' All rows for that UHID+BillNo are included regardless
' of their own SubDepartmentName.
'
' Column layout (10 cols):
'   A=Sr.No  B=UHID  C=Bill No  D=Discharge Date
'   E=Patient Name  F=Doctor Name  G=Surgery Name
'   H=Net Amount  I=Primary Doc Share (blank - manual)
'   J=Asst. Doc Share (blank - manual)
'
' For each UHID+BillNo:
'   - All non-orange data rows are listed
'   - One orange summary row is appended below the group
'     with UHID, BillNo, Discharge Date, Patient Name
'     and the sum of Net Amount (Col H)
'     Primary Doc Share and Asst. Doc Share remain blank
'
' IVF bills are excluded from all other payout sheets
' (Casualty, Surgeon Payouts, Package Payouts,
'  Physician Payouts) via ClassifyAllBills returning "IVF".
' =====================================================
Sub CreateIVFBills()
    If Not IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_IVF) Then Exit Sub

    Dim wsF  As Worksheet, wsI As Worksheet
    Dim lastRowF As Long, i As Long



    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found. Please run All Modules first.", _
               vbExclamation, "IVF Bills"
        GoTo IVFCleanup
    End If

    ' =============================================
    ' Read FinalClean into array once — used by both
    ' STEP 1 (IVF bill identification) and STEP 4
    ' (data row writing). One COM call replaces all
    ' per-cell reads in both loops.
    ' =============================================
    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row

    Dim ivfFcData As Variant
    ivfFcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    ' =============================================
    ' STEP 1: Identify all IVF UHID+BillNo keys
    ' A bill qualifies if ANY of its rows has
    ' SubDepartmentName (Col F) = "IVF"
    ' =============================================
    Dim dictIVFBills As Object
    Set dictIVFBills = CreateObject("Scripting.Dictionary"): dictIVFBills.CompareMode = 1

    For i = 2 To lastRowF
        Dim ivfU As String: ivfU = Trim(CStr(ivfFcData(i, FC_UHID)))
        If ivfU <> "" Then
            If Trim(UCase(CStr(ivfFcData(i, FC_SUBDEPT)))) = SUBDEPT_IVF Then
                Dim ivfBk As String: ivfBk = ivfU & "|" & Trim(CStr(ivfFcData(i, FC_BILLNO)))
                If Not dictIVFBills.exists(ivfBk) Then dictIVFBills(ivfBk) = True
            End If
        End If
    Next i

    If dictIVFBills.Count = 0 Then
        MsgBox "No IVF bills found in FinalClean.", vbInformation, "IVF Bills"
        GoTo IVFCleanup
    End If

    ' =============================================
    ' STEP 2: Delete and recreate IVF sheet
    ' =============================================
    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_IVF).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsI = GetTargetWB().Sheets.Add
    wsI.name = SHEET_IVF
    wsI.Tab.Color = GetSpecialtySheetTabColor(SHEET_IVF, GetCurrentHospitalSystem())

    ' =============================================
    ' STEP 3: Write column headers (Row 1)
    ' =============================================
    Dim ivfHdr As Variant
    ivfHdr = GetSpecialtySheetHeaders(SHEET_IVF, GetCurrentHospitalSystem())
    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsI, writeRow, ivfHdr)

    ' Freeze row 1
    wsI.Activate
    wsI.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsI.Cells(1, 1).Select

    ' Row 2: section banner

    ' =============================================
    ' STEP 4: Write data rows grouped by UHID+BillNo
    ' For each bill: all non-orange rows (colour coded),
    ' then one orange summary row.
    '
    ' All reads from ivfFcData array — zero COM reads
    ' inside either loop. Summary row detection uses
    ' blank ServiceName sentinel (no colour reads).
    ' =============================================

    ' Build summary row dict once — O(lastRowF)
    Dim dictIVFSumRows As Object
    Set dictIVFSumRows = BuildSumRowDict(ivfFcData, lastRowF)

    Dim srNo  As Long: srNo = 1
    Dim bkVar As Variant

    For Each bkVar In dictIVFBills.Keys
        Dim bkStr  As String: bkStr = CStr(bkVar)
        Dim bkPts  As Variant: bkPts = Split(bkStr, "|")
        Dim bkU    As String: bkU = bkPts(0)
        Dim bkB    As String: bkB = bkPts(1)
        If Not BillPassesFilter(bkB) Then GoTo NextIVFBill

        Dim billNetSum  As Double: billNetSum = 0
        Dim dischargeV  As Variant: dischargeV = ""
        Dim patNameV    As String: patNameV = ""
        Dim ivfBillStart As Long: ivfBillStart = writeRow   ' first data row for this bill

        ' O(1) summary row lookup
        Dim ivfLOS     As Variant: ivfLOS = ""
        Dim ivfComp    As String: ivfComp = ""
        Dim ivfBedType As String: ivfBedType = ""
        Dim ivfSumKey  As String: ivfSumKey = bkU & "|" & bkB
        If dictIVFSumRows.exists(ivfSumKey) Then
            Dim ivfSR As Long: ivfSR = CLng(dictIVFSumRows(ivfSumKey))
            ivfLOS = val(ivfFcData(ivfSR, FC_LOS))
            ivfComp = FirstWord(CStr(ivfFcData(ivfSR, FC_COMP)))
            ivfBedType = CStr(ivfFcData(ivfSR, FC_BEDTYPE))
        End If

        ' Write all data rows for this bill — reads from ivfFcData array
        For i = 2 To lastRowF
            If Trim(CStr(ivfFcData(i, FC_UHID))) = bkU And _
               Trim(CStr(ivfFcData(i, FC_BILLNO))) = bkB Then

                ' Skip orange summary rows — blank ServiceName = summary row
                If Trim(CStr(ivfFcData(i, FC_SVCNAME))) = "" Then GoTo NextIVFRow

                Dim rNetAmt As Double: rNetAmt = val(ivfFcData(i, FC_NETAMT))
                billNetSum = billNetSum + rNetAmt

                ' Skip Room Rent, Pharmacy and Other Charges rows
                Dim ivfSvc As String: ivfSvc = Trim(UCase(CStr(ivfFcData(i, FC_SVCNAME))))
                If ivfSvc = SVC_ROOM_RENT Or ivfSvc = SVC_PHARMACY Or ivfSvc = SVC_OTHER_CHARGES Then GoTo NextIVFRow

                ' Capture discharge and patient name from first data row
                If dischargeV = "" Then
                    dischargeV = ivfFcData(i, FC_DISCHARGE)
                    patNameV = Trim(CStr(ivfFcData(i, FC_PATNAME)))
                End If

                wsI.Cells(writeRow, 1).Value = srNo
                wsI.Cells(writeRow, 2).Value = bkU
                wsI.Cells(writeRow, 3).Value = ivfFcData(ivfSR, FC_IPNO)   ' IPNo
                wsI.Cells(writeRow, 4).Value = bkB
                wsI.Cells(writeRow, 5).Value = ivfFcData(i, FC_DISCHARGE)
                wsI.Cells(writeRow, 6).Value = Trim(CStr(ivfFcData(i, FC_PATNAME)))
                wsI.Cells(writeRow, 7).Value = Trim(CStr(ivfFcData(i, FC_PERFDOC)))
                wsI.Cells(writeRow, 8).Value = Trim(CStr(ivfFcData(i, FC_ITEMNAME)))
                wsI.Cells(writeRow, 9).Value = Round(rNetAmt, 0)
                wsI.Cells(writeRow, 10).Value = ivfBedType
                wsI.Cells(writeRow, 11).Value = Round(rNetAmt * GetCurrentIvfPrimaryPct(), 0)  ' J = System Pri.Doc Share
                ' K(11) = Final Pri.Doc Share — copy of J, italic, colourless
                wsI.Cells(writeRow, 12).Value = Round(rNetAmt * GetCurrentIvfPrimaryPct(), 0)
                wsI.Cells(writeRow, 12).Font.Italic = True
                wsI.Cells(writeRow, 13).Value = Round(rNetAmt * GetCurrentIvfAsstPct(), 0)    ' L = System Asst.Doc Share
                ' M(13) = Final Asst.Doc Share — copy of L, italic, colourless
                wsI.Cells(writeRow, 14).Value = Round(rNetAmt * GetCurrentIvfAsstPct(), 0)
                wsI.Cells(writeRow, 14).Font.Italic = True
                wsI.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                wsI.Cells(writeRow, 9).NumberFormat = "#,##0"
                wsI.Cells(writeRow, 11).NumberFormat = "#,##0"
                wsI.Cells(writeRow, 12).NumberFormat = "#,##0"
                wsI.Cells(writeRow, 13).NumberFormat = "#,##0"
                wsI.Cells(writeRow, 14).NumberFormat = "#,##0"

                Call ApplySPRowHighlight(wsI, writeRow, bkB, ivfComp, IVF_COLS, ivfLOS)
                If IsNumeric(ivfLOS) Then If CDbl(ivfLOS) <= 1 Then wsI.Cells(writeRow, 7).Font.Bold = True
                ' K(11) and M(13) always colourless
                wsI.Cells(writeRow, 12).Interior.ColorIndex = xlColorIndexNone
                wsI.Cells(writeRow, 14).Interior.ColorIndex = xlColorIndexNone

                writeRow = writeRow + 1: srNo = srNo + 1
            End If
NextIVFRow:
        Next i

NextIVFBill:
    Next bkVar

    ' =============================================
    ' STEP 5: Borders and column widths
    ' =============================================
    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsI.Delete
        Application.DisplayAlerts = True
        GoTo IVFCleanup
    End If

    If writeRow > 2 Then
        Call ApplyBorders(wsI, 2, writeRow - 1, IVF_COLS)
        ' Thick outside border over J(11)-K(13) [Final Pri + Final Asst share cols]
        Call ApplyThickOutsideBorder(wsI, 1, writeRow - 1, 12, 14)
    End If

    Call ApplyStdColWidths(wsI, IVF_COLS, 11)

    wsI.Cells(1, 1).Select
    wsI.Activate

IVFCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    If Not bSilentMode Then MsgBox "IVF Bills sheet created successfully! " & dictIVFBills.Count & " bill(s) processed.", vbInformation, "IVF Bills"

End Sub
' =====================================================
' IPD RADIO
'
' Builds the "IPD Radio" sheet from FinalClean rows
' where ServiceName = RADIOLOGY SERVICES.
'
' Five sections — rows are routed by keyword match on
' ItemName (case-insensitive):
'   1. MRI     — ItemName contains "MRI"
'   2. CT      — ItemName contains "CT"
'   3. USG     — ItemName contains "USG" or "DOPPLER"
'   4. X-RAY   — ItemName contains "X-RAY" or "XRAY"
'   5. 2D ECHO — ItemName contains "2D ECHO" or "2DECHO"
'
' Column layout (15 cols):
'   A=Sr.No  B=UHID  C=Bill No  D=Discharge Date
'   E=Patient Name  F=Doctor Name  G=Admitting Doctor
'   H=Procedure (ItemName)
'   I=System Doc Share (Procedure Charges = row NetAmount)
'   J=Final Doc Share  (copy of I, italic — manual edit)
'   K=Net Amount (bill total from orange summary row)
'   L=BedType  M=LOS  N=Company Name  O=(blank)
'
' Each section is grouped by doctor.
' Row highlight: Yellow=LOS<=1, Blue=Corp, Purple=both.
' Bucket sort per doctor: plain rows first, blue (Corp+CR) last.
' Col J(10) and O(15) always colourless.
' =====================================================
Sub CreateIPDRadio()

    Dim wsF As Worksheet, wsR As Worksheet
    Dim lastRowF As Long, i As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found. Please run All Modules first.", _
               vbExclamation, "IPD Radio"
        GoTo RadioCleanup
    End If

    ' Delete and recreate IPD Radio sheet
    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_IPD_RADIO).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsR = GetTargetWB().Sheets.Add
    wsR.name = SHEET_IPD_RADIO
    wsR.Tab.Color = GetSpecialtySheetTabColor(SHEET_IPD_RADIO, GetCurrentHospitalSystem())

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row

    ' Read FinalClean into array — one COM call
    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    ' Build summary row dict — maps "UHID|BillNo" -> row index of orange row
    Dim dictSumRows As Object
    Set dictSumRows = BuildSumRowDict(fcData, lastRowF)

    ' -------------------------------------------------------
    ' SECTION DEFINITIONS
    ' Each entry: section name, keyword(s) to match in ItemName
    ' Keyword matching: case-insensitive InStr
    ' Priority order: 2D ECHO checked before CT to avoid
    ' "2D ECHO CT" being misclassified.
    ' Order: MRI, CT, USG, 2D ECHO, X-RAY
    ' -------------------------------------------------------
    Dim RADIO_COLS As Long: RADIO_COLS = 16

    Dim radioSections(4) As String
    radioSections(0) = "MRI"
    radioSections(1) = "CT"
    radioSections(2) = "USG"
    radioSections(3) = "2D ECHO"
    radioSections(4) = "X-RAY"

    ' One dictionary per section: key=DocName, value=Collection of row arrays
    ' row array (12 elements):
    '   0=UHID  1=BillNo  2=Discharge  3=PatName  4=DocName
    '   5=AdmDoc  6=ItemName  7=RowAmt  8=BillNetAmt
    '   9=LOS  10=CompName  11=BedType
    Dim sectDicts(4) As Object
    Dim s As Long
    For s = 0 To 4
        Set sectDicts(s) = CreateObject("Scripting.Dictionary")
        sectDicts(s).CompareMode = 1
    Next s

    Dim isAundh As Boolean:   isAundh   = (UCase(GetCurrentHospitalSystem()) = UCase(SYS_AUNDH))
    Dim dict2DEcho As Object: Set dict2DEcho = CreateObject("Scripting.Dictionary"): dict2DEcho.CompareMode = 1

    ' -------------------------------------------------------
    ' SINGLE PASS: collect all rows
    ' Aundh 2D intercept runs BEFORE the SVC_RADIOLOGY filter
    ' so 2D items under any service name are captured.
    ' -------------------------------------------------------
    Dim rU       As String
    Dim rB       As String
    Dim rItem    As String
    Dim rItemUp  As String
    Dim rAmt     As Double
    Dim rBk      As String
    Dim rNetAmt  As Double
    Dim rLOS     As Variant
    Dim rComp    As String
    Dim rBedType As String
    Dim rSR      As Long
    Dim rDoc     As String
    Dim rRow(12) As Variant
    Dim rSect    As Long
    Dim newRCol  As Collection

    For i = 2 To lastRowF

        rItem   = Trim(CStr(fcData(i, FC_ITEMNAME)))
        rItemUp = UCase(rItem)

        ' Aundh: catch ALL rows with "2D" in ItemName before the radiology filter
        If isAundh And InStr(rItemUp, "2D") > 0 Then
            rU   = Trim(CStr(fcData(i, FC_UHID)))
            rB   = Trim(CStr(fcData(i, FC_BILLNO)))
            rAmt = val(fcData(i, FC_NETAMT))
            If rU = "" Then GoTo NextRadioRow
            If rAmt = 0 Then GoTo NextRadioRow
            If Not BillPassesFilter(rB) Then GoTo NextRadioRow

            rBk = rU & "|" & rB
            rNetAmt = 0: rLOS = "": rComp = "": rBedType = ""
            If dictSumRows.exists(rBk) Then
                rSR      = CLng(dictSumRows(rBk))
                rNetAmt  = val(fcData(rSR, FC_NETAMT))
                rLOS     = val(fcData(rSR, FC_LOS))
                rComp    = FirstWord(CStr(fcData(rSR, FC_COMP)))
                rBedType = CStr(fcData(rSR, FC_BEDTYPE))
            End If

            rDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
            If rDoc = "" Then rDoc = "(No Doctor)"

            rRow(0) = rU:   rRow(1) = rB:   rRow(12) = fcData(i, FC_IPNO)
            rRow(2) = fcData(i, FC_DISCHARGE): rRow(3) = fcData(i, FC_PATNAME)
            rRow(4) = rDoc: rRow(5) = Trim(CStr(fcData(i, FC_ADMDOC)))
            rRow(6) = rItem: rRow(7) = rAmt: rRow(8) = rNetAmt
            rRow(9) = rLOS: rRow(10) = rComp: rRow(11) = rBedType

            If Not dict2DEcho.exists(rDoc) Then
                Set newRCol = New Collection
                dict2DEcho.Add rDoc, newRCol
            End If
            dict2DEcho(rDoc).Add rRow
            GoTo NextRadioRow
        End If

        ' Only Radiology Services rows for IPD Radio
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) <> SVC_RADIOLOGY Then GoTo NextRadioRow

        rU   = Trim(CStr(fcData(i, FC_UHID)))
        rB   = Trim(CStr(fcData(i, FC_BILLNO)))
        rAmt = val(fcData(i, FC_NETAMT))

        If rU = "" Then GoTo NextRadioRow
        If rAmt = 0 Then GoTo NextRadioRow
        If Not BillPassesFilter(rB) Then GoTo NextRadioRow

        ' Classify by keyword — 2D ECHO checked first to avoid CT collision
        rSect = -1
        If InStr(rItemUp, "2D ECHO") > 0 Or InStr(rItemUp, "2DECHO") > 0 Then
            rSect = 3
        ElseIf InStr(rItemUp, "MRI") > 0 Then
            rSect = 0
        ElseIf InStr(rItemUp, "USG") > 0 Or InStr(rItemUp, "DOPPLER") > 0 Then
            rSect = 2
        ElseIf InStr(rItemUp, "X-RAY") > 0 Or InStr(rItemUp, "XRAY") > 0 Then
            rSect = 4
        ElseIf InStr(rItemUp, "CT") > 0 Then
            rSect = 1
        End If
        If rSect < 0 Then GoTo NextRadioRow

        rBk = rU & "|" & rB
        rNetAmt = 0: rLOS = "": rComp = "": rBedType = ""
        If dictSumRows.exists(rBk) Then
            rSR      = CLng(dictSumRows(rBk))
            rNetAmt  = val(fcData(rSR, FC_NETAMT))
            rLOS     = val(fcData(rSR, FC_LOS))
            rComp    = FirstWord(CStr(fcData(rSR, FC_COMP)))
            rBedType = CStr(fcData(rSR, FC_BEDTYPE))
        End If

        rDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
        If rDoc = "" Then rDoc = "(No Doctor)"

        rRow(0) = rU:   rRow(1) = rB:   rRow(12) = fcData(i, FC_IPNO)
        rRow(2) = fcData(i, FC_DISCHARGE): rRow(3) = fcData(i, FC_PATNAME)
        rRow(4) = rDoc: rRow(5) = Trim(CStr(fcData(i, FC_ADMDOC)))
        rRow(6) = rItem: rRow(7) = rAmt: rRow(8) = rNetAmt
        rRow(9) = rLOS: rRow(10) = rComp: rRow(11) = rBedType

        If Not sectDicts(rSect).exists(rDoc) Then
            Set newRCol = New Collection
            sectDicts(rSect).Add rDoc, newRCol
        End If
        sectDicts(rSect)(rDoc).Add rRow

NextRadioRow:
    Next i

    ' -------------------------------------------------------
    ' WRITE SHEET
    ' Row 1 = column headers (frozen)
    ' Then for each section: section banner + rows by doctor
    ' -------------------------------------------------------
    Dim radioHdr As Variant
    radioHdr = GetSpecialtySheetHeaders(SHEET_IPD_RADIO, GetCurrentHospitalSystem())

    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsR, writeRow, radioHdr)

    ' Freeze row 1
    wsR.Activate
    wsR.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsR.Cells(1, 1).Select

    Dim totalRows As Long: totalRows = 0
    Dim isBorseR As Boolean: isBorseR = (UCase(GetCurrentHospitalSystem()) = UCase(SYS_BORSE))

    For s = 0 To 4

        If sectDicts(s).Count = 0 Then GoTo NextSection

        Dim sectHdrRow As Long: sectHdrRow = writeRow

        Dim rDocKey As Variant, rDocCol As Collection
        Dim rRd As Variant, rSrNo As Long
        rSrNo = 1

        For Each rDocKey In sectDicts(s).Keys
            Set rDocCol = sectDicts(s)(rDocKey)
            Dim rTS As Long: rTS = writeRow

            ' Bucket sort: plain rows first, blue (Corp+CR) last
            Dim rBkt(1) As Collection
            Dim rBktI As Long
            For rBktI = 0 To 1: Set rBkt(rBktI) = New Collection: Next rBktI
            For Each rRd In rDocCol
                rBkt(GetHighlightBucket(CStr(rRd(1)), CStr(rRd(10)))).Add rRd
            Next rRd

            For rBktI = 0 To 1
                For Each rRd In rBkt(rBktI)
                    wsR.Cells(writeRow, 1).Value = rSrNo
                    wsR.Cells(writeRow, 2).Value = rRd(0)    ' UHID
                    wsR.Cells(writeRow, 3).Value = rRd(12)   ' IPNo
                    wsR.Cells(writeRow, 4).Value = rRd(1)    ' Bill No
                    wsR.Cells(writeRow, 5).Value = rRd(2)    ' Discharge Date
                    wsR.Cells(writeRow, 6).Value = rRd(3)    ' Patient Name
                    wsR.Cells(writeRow, 7).Value = rRd(4)    ' Doctor Name
                    wsR.Cells(writeRow, 8).Value = rRd(5)    ' G = Admitting Doctor
                    wsR.Cells(writeRow, 9).Value = rRd(6)    ' H = Procedure (ItemName)
                    wsR.Cells(writeRow, 10).Value = Round(val(rRd(7)), 0)    ' I = System Doc Share
                    ' J(10) = Final Doc Share — copy of I, italic, always colourless
                    ' Exception: when Performing Doctor is INHOUSE, Final Doc Share = 0
                    Dim rDocUp As String: rDocUp = UCase(Trim(CStr(rRd(4))))
                    If isBorseR And s = 4 Then
                        Dim slashCnt As Long
                        slashCnt = Len(UCase(CStr(rRd(6)))) - Len(Replace(UCase(CStr(rRd(6))), "/", ""))
                        wsR.Cells(writeRow, 11).Value = IIf(slashCnt >= 2, 150, IIf(slashCnt = 1, 100, 50))
                    ElseIf isBorseR And s = 2 Then
                        If rDocUp = "INHOUSE" Then
                            wsR.Cells(writeRow, 11).Value = 0
                        ElseIf InStr(rDocUp, "KEDAR ATHAWALE") > 0 Then
                            wsR.Cells(writeRow, 11).FormulaR1C1 = "=ROUND(RC[-1]/1.15*0.42,0)"
                        Else
                            wsR.Cells(writeRow, 11).FormulaR1C1 = "=ROUND(RC[-1]/1.15*0.4,0)"
                        End If
                    ElseIf isBorseR And s = 3 Then
                        wsR.Cells(writeRow, 11).FormulaR1C1 = "=ROUND(RC[-1]/1.15*0.4,0)"
                    Else
                        wsR.Cells(writeRow, 11).Value = IIf(rDocUp = "INHOUSE", 0, Round(val(rRd(7)), 0))
                    End If
                    wsR.Cells(writeRow, 11).Font.Italic = True
                    wsR.Cells(writeRow, 12).Value = Round(val(rRd(8)), 0)   ' K = Net Amount
                    wsR.Cells(writeRow, 13).Value = rRd(11)  ' L = BedType
                    wsR.Cells(writeRow, 14).Value = rRd(9)   ' M = LOS
                    wsR.Cells(writeRow, 15).Value = rRd(10)  ' N = Company Name
                    wsR.Cells(writeRow, 16).Value = radioSections(s)  ' P = Section name
                    wsR.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                    wsR.Cells(writeRow, 10).NumberFormat = "#,##0"
                    wsR.Cells(writeRow, 11).NumberFormat = "#,##0"
                    wsR.Cells(writeRow, 12).NumberFormat = "#,##0"
                    Call ApplySPRowHighlight(wsR, writeRow, CStr(rRd(1)), CStr(rRd(10)), RADIO_COLS, rRd(9))
                    If IsNumeric(rRd(9)) Then If CDbl(rRd(9)) <= 1 Then wsR.Cells(writeRow, 14).Font.Bold = True
                    wsR.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone
                    writeRow = writeRow + 1: rSrNo = rSrNo + 1: totalRows = totalRows + 1
                Next rRd
            Next rBktI

            ' Doctor summary row
        Next rDocKey

        Call ApplyBorders(wsR, 2, writeRow - 1, RADIO_COLS)

NextSection:
    Next s

    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsR.Delete
        Application.DisplayAlerts = True
        GoTo RadioCleanup
    End If

    ' Thick outside border over System/Final Doc Share cols I(9)-J(10) — full sheet height
    If writeRow > 2 Then Call ApplyThickOutsideBorder(wsR, 1, writeRow - 1, 10, 11)

    Call ApplyStdColWidths(wsR, RADIO_COLS, 10)

    wsR.Cells(1, 1).Select
    wsR.Activate

    ' -------------------------------------------------------
    ' 2D ECHO SHEET (Aundh only)
    ' -------------------------------------------------------
    Dim total2DRows As Long: total2DRows = 0
    If isAundh Then
        On Error Resume Next
        Application.DisplayAlerts = False
        GetTargetWB().Sheets(SHEET_2D_ECHO).Delete
        Application.DisplayAlerts = True
        On Error GoTo 0

        If dict2DEcho.Count > 0 Then
            Dim ws2D As Worksheet
            Set ws2D = GetTargetWB().Sheets.Add
            ws2D.name = SHEET_2D_ECHO
            ws2D.Tab.Color = GetSpecialtySheetTabColor(SHEET_2D_ECHO, GetCurrentHospitalSystem())

            Dim echoHdr As Variant
            echoHdr = GetSpecialtySheetHeaders(SHEET_2D_ECHO, GetCurrentHospitalSystem())

            Dim echoWriteRow As Long: echoWriteRow = 1
            Call WriteColHeaders(ws2D, echoWriteRow, echoHdr)

            ws2D.Activate
            ws2D.Rows(2).Select
            ActiveWindow.FreezePanes = True
            ws2D.Cells(1, 1).Select

            Dim echoSrNo As Long: echoSrNo = 1
            Dim eDocKey As Variant, eDocCol As Collection, eRd As Variant
            For Each eDocKey In dict2DEcho.Keys
                Set eDocCol = dict2DEcho(eDocKey)

                Dim eBkt(1) As Collection
                Dim eBktI As Long
                For eBktI = 0 To 1: Set eBkt(eBktI) = New Collection: Next eBktI
                For Each eRd In eDocCol
                    eBkt(GetHighlightBucket(CStr(eRd(1)), CStr(eRd(10)))).Add eRd
                Next eRd

                For eBktI = 0 To 1
                    For Each eRd In eBkt(eBktI)
                        ws2D.Cells(echoWriteRow, 1).Value = echoSrNo
                        ws2D.Cells(echoWriteRow, 2).Value = eRd(0)    ' UHID
                        ws2D.Cells(echoWriteRow, 3).Value = eRd(12)   ' IPNo
                        ws2D.Cells(echoWriteRow, 4).Value = eRd(1)    ' Bill No
                        ws2D.Cells(echoWriteRow, 5).Value = eRd(2)    ' Discharge Date
                        ws2D.Cells(echoWriteRow, 6).Value = eRd(3)    ' Patient Name
                        ws2D.Cells(echoWriteRow, 7).Value = eRd(4)    ' Performing Doctor
                        ws2D.Cells(echoWriteRow, 8).Value = eRd(5)    ' Admitting Doctor
                        ws2D.Cells(echoWriteRow, 9).Value = eRd(6)    ' Procedure
                        ws2D.Cells(echoWriteRow, 10).Value = Round(val(eRd(7)), 0)  ' System Doc Share
                        Dim eDocUp As String: eDocUp = UCase(Trim(CStr(eRd(4))))
                        ws2D.Cells(echoWriteRow, 11).Value = IIf(eDocUp = "INHOUSE", 0, Round(val(eRd(7)), 0))
                        ws2D.Cells(echoWriteRow, 11).Font.Italic = True
                        ws2D.Cells(echoWriteRow, 12).Value = Round(val(eRd(8)), 0)  ' Net Amount
                        ws2D.Cells(echoWriteRow, 13).Value = eRd(11)  ' BedType
                        ws2D.Cells(echoWriteRow, 14).Value = eRd(9)   ' LOS
                        ws2D.Cells(echoWriteRow, 15).Value = eRd(10)  ' Company Name
                        ws2D.Cells(echoWriteRow, 16).Value = "2D ECHO" ' Section
                        ws2D.Cells(echoWriteRow, 5).NumberFormat = "dd-mmm-yyyy"
                        ws2D.Cells(echoWriteRow, 10).NumberFormat = "#,##0"
                        ws2D.Cells(echoWriteRow, 11).NumberFormat = "#,##0"
                        ws2D.Cells(echoWriteRow, 12).NumberFormat = "#,##0"
                        Call ApplySPRowHighlight(ws2D, echoWriteRow, CStr(eRd(1)), CStr(eRd(10)), RADIO_COLS, eRd(9))
                        If IsNumeric(eRd(9)) Then If CDbl(eRd(9)) <= 1 Then ws2D.Cells(echoWriteRow, 14).Font.Bold = True
                        ws2D.Cells(echoWriteRow, 11).Interior.ColorIndex = xlColorIndexNone
                        echoWriteRow = echoWriteRow + 1: echoSrNo = echoSrNo + 1: total2DRows = total2DRows + 1
                    Next eRd
                Next eBktI
            Next eDocKey

            Call ApplyBorders(ws2D, 2, echoWriteRow - 1, RADIO_COLS)
            If echoWriteRow > 2 Then Call ApplyThickOutsideBorder(ws2D, 1, echoWriteRow - 1, 10, 11)
            Call ApplyStdColWidths(ws2D, RADIO_COLS, 10)
            ws2D.Cells(1, 1).Select
            ws2D.Activate
        End If
    End If

    ' Equipment sheet is created alongside IPD Radio (suppress its own MsgBox)
    Dim wasSilentR As Boolean: wasSilentR = bSilentMode
    bSilentMode = True
    If IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_EQUIPMENT) Then Call CreateEquipmentSheet
    bSilentMode = wasSilentR

RadioCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    If Not bSilentMode Then
        Dim radioMsg As String
        If isAundh Then
            radioMsg = "IPD Radio: " & totalRows & " row(s)."
            If total2DRows > 0 Then radioMsg = radioMsg & "  2D Echo: " & total2DRows & " row(s)."
        Else
            radioMsg = "IPD Radio sheet created successfully! " & totalRows & " row(s) across 5 sections."
        End If
        MsgBox radioMsg, vbInformation, "IPD Radio"
    End If

End Sub
' =====================================================
' LACTATION SHEET
' Layout (9 cols):
'   A=Sr.No  B=UHID  C=Bill No  D=Discharge Date
'   E=Patient Name  F=Performing Doctor (hardcoded)
'   G=Admitting Doctor  H=Procedure (hardcoded)
'   I=Final Payout (hardcoded 700, thick border, no colour)
'
' Source: FinalClean orange summary rows where
'         Patient Name contains "Baby of" (case-insensitive)
' =====================================================
Sub CreateLactation()
    If Not IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_LACTATION) Then Exit Sub

    Dim wsF As Worksheet, wsL As Worksheet
    Dim lastRowF As Long, i As Long, writeRow As Long, srNo As Long

    On Error GoTo LactationCleanup

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' ---- Get/recreate sheet ----
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets(SHEET_LACTATION).Delete
    Application.DisplayAlerts = True
    On Error GoTo LactationCleanup

    Set wsL = GetTargetWB().Sheets.Add(Before:=GetTargetWB().Sheets(1))
    wsL.name = SHEET_LACTATION
    wsL.Tab.Color = GetSpecialtySheetTabColor(SHEET_LACTATION, GetCurrentHospitalSystem())

    ' ---- Header row ----
    writeRow = 1
    Dim lacHdr As Variant
    lacHdr = GetSpecialtySheetHeaders(SHEET_LACTATION, GetCurrentHospitalSystem())
    Call WriteColHeaders(wsL, writeRow, lacHdr)   ' writes row 1, advances writeRow to 2

    ' Freeze row 1
    wsL.Activate
    wsL.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsL.Cells(1, 1).Select

    ' Row 2: section banner

    ' ---- Read FinalClean into array ----
    lastRowF = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row
    If lastRowF < 2 Then GoTo LactationDone

    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    ' ---- Scan orange summary rows for "Baby of" in Patient Name ----
    ' Orange summary rows are identified by blank ServiceName (FC_SVCNAME, col 7)
    ' — the same sentinel used throughout CoreProcessing. Interior.Color comparison
    ' is unreliable at runtime due to theme colour resolution.
    srNo = 1
    For i = 2 To lastRowF
        ' Orange summary row sentinel: blank ServiceName in col 7
        If Trim(CStr(fcData(i, FC_SVCNAME))) <> "" Then GoTo NextLacRow

        ' Read patient name — fallback to live cell if array is empty
        Dim patName As String
        patName = Trim(CStr(fcData(i, FC_PATNAME)))
        If patName = "" Then patName = Trim(CStr(wsF.Cells(i, FC_PATNAME).Value))

        ' Case-insensitive substring match — "Baby of" anywhere in the name
        If InStr(1, LCase(patName), "baby of") = 0 Then GoTo NextLacRow

        ' Match found — write row to Lactation sheet
        wsL.Cells(writeRow, 1).Value = srNo                                    ' A = Sr.No
        wsL.Cells(writeRow, 2).Value = Trim(CStr(fcData(i, FC_UHID)))         ' B = UHID
        wsL.Cells(writeRow, 3).Value = Trim(CStr(fcData(i, FC_IPNO)))          ' C = IPNo
        wsL.Cells(writeRow, 4).Value = Trim(CStr(fcData(i, FC_BILLNO)))       ' D = Bill No
        wsL.Cells(writeRow, 5).Value = fcData(i, FC_DISCHARGE)                ' D = Discharge Date
        wsL.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
        wsL.Cells(writeRow, 6).Value = patName                                 ' E = Patient Name
        wsL.Cells(writeRow, 7).Value = "Priyanka Pote"                        ' F = Performing Doctor (hardcoded)
        wsL.Cells(writeRow, 8).Value = Trim(CStr(fcData(i, FC_ADMDOC)))       ' G = Admitting Doctor
        wsL.Cells(writeRow, 9).Value = "Lactation Consultation"               ' H = Procedure (hardcoded)
        wsL.Cells(writeRow, 10).Value = 700                                    ' I = Final Payout (hardcoded)
        wsL.Cells(writeRow, 10).NumberFormat = "#,##0"

        ' Colour coding on cols A-H (same rules as other sheets); col I always white
        Dim lacComp As String: lacComp = Trim(CStr(fcData(i, FC_COMP)))
        Dim lacBill As String: lacBill = Trim(CStr(fcData(i, FC_BILLNO)))
        If Not BillPassesFilter(lacBill) Then GoTo NextLacRow
        Dim lacLOS  As Variant: lacLOS = fcData(i, FC_LOS)
        Call ApplySPRowHighlight(wsL, writeRow, lacBill, lacComp, 10, lacLOS)
        wsL.Cells(writeRow, 10).Interior.ColorIndex = xlColorIndexNone          ' J = always white

        srNo = srNo + 1
        writeRow = writeRow + 1

NextLacRow:
    Next i

LactationDone:
    ' ---- Borders ----
    If writeRow > 2 Then
        ' Thin grid for all data
    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsL.Delete
        Application.DisplayAlerts = True
        GoTo LactationCleanup
    End If

        Call ApplyBorders(wsL, 1, writeRow - 1, 10)

        ' Thick outside border on col I (Final Payout) — header through last data row
        Call ApplyThickOutsideBorder(wsL, 1, writeRow - 1, 10, 10)
    End If

    Call ApplyStdColWidths(wsL, 10, 10)

    wsL.Cells(1, 1).Select: wsL.Activate

    If Not bSilentMode Then
        MsgBox "Lactation sheet created successfully! " & (srNo - 1) & " row(s) written.", _
               vbInformation, "Lactation"
    End If

LactationCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub
' =====================================================
' HELPER: PROPER CASE - First letter of each word caps
' =====================================================
Function ProperCaseDP(s As String) As String
    ' Strip any existing Dr. / Dr / DR. / DR title prefix so the
    ' caller's explicit "Dr " prefix is never doubled.
    ' e.g. "Dr.Mudit Maheshwari" -> "Mudit Maheshwari" -> proper case -> "Mudit Maheshwari"
    Dim cleaned As String: cleaned = Trim(s)
    Dim upC As String:     upC = UCase(cleaned)

    If Left(upC, 3) = "DR." Then
        cleaned = Trim(Mid(cleaned, 4))
    ElseIf Left(upC, 3) = "DR " Then
        cleaned = Trim(Mid(cleaned, 4))
    End If

    Dim words() As String
    Dim i As Long
    words = Split(cleaned, " ")
    For i = 0 To UBound(words)
        If Len(words(i)) > 0 Then
            words(i) = UCase(Left(words(i), 1)) & LCase(Mid(words(i), 2))
        End If
    Next i
    ProperCaseDP = Join(words, " ")
End Function
' =====================================================
' DOC PAYOUT
'
' Reads from existing payout sheets (Surgeon Payouts,
' Package Payouts, Physician Payouts, IVF) and creates
' a single "Doc Payout" sheet.
'
' Layout: two doctors side by side.
'   Doctors 1, 3, 5 ... in columns B:I  (startCol = 2)
'   Doctors 2, 4, 6 ... in columns K:R  (startCol = 11)
' After each left+right pair, leave 1 blank row before
' the next pair.
'
' Amount columns per source sheet/section:
'   Surgeon Payouts  - Main      : col I(9)  = Final Doc Share
'   Package Payouts  - Main      : col I(9)  = Final Doc Share
'   Surgeon Payouts  - Procedures: col H(8)  = Procedure Charges
'   Package Payouts  - Procedures: col H(8)  = Procedure Charges
'   Physician Payouts- Main      : col P(16) = Payout Amount
'   Physician Payouts- Cross Visits: col G(7)= Cross Visit Amount
'   Physician Payouts- Procedures: col H(8)  = Procedure Charges
'   IVF sheet                    : col H(8)  = Net Amount
'
' Output column headers (8 cols):
'   Sr.No | UHID | Patient Name | Surgery/LOS | BedType | Discharge Date | Amount | Payor
' =====================================================

' =====================================================
' DOC PAYOUT
'
' Creates a single "Doc Payout" sheet (column B onwards).
' One block per doctor, sorted alphabetically by first name.
' Layout per doctor (cols B-L):
'   B=Sr.No  C=UHID  D=Patient Name  E=Details  F=BedType
'   G=Discharge Date  H=Amount  I=Payor  J=(blank)
'   K=Doc Name  L=LOS  (department reserved for future)
'
' Three sections per doctor:
'   1. Surgical / Medical Management Admissions
'      - SP main (Amount=col J DocShare, Payor=col N CompName)
'      - PP main (Amount=col J FinalDocShare, Payor=col O CompName)
'      - PH main (Amount=col Q PayoutAmt, Payor=col U CompName)
'   2. Procedures
'      - SP Procedures (Amount=col I, Payor=col N CompName)
'      - PP Procedures (Amount=col I, Payor=col N CompName)
'      - PH Procedures (Amount=col I, Payor=col U CompName)
'   3. IPD Consultations (from SP Consultations Payout and PH Cross Visits)
'
' No total rows. No repeated headers. Sorted by Discharge Date within each section.
' =====================================================
Sub CreateDocPayout()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' ---- Load source sheets ----
    Dim wsSP   As Worksheet
    Dim wsPP   As Worksheet
    Dim wsPhys As Worksheet

    On Error Resume Next
    Set wsSP = ThisWorkbook.Sheets(SHEET_BLDUP_SURGEONS)
    Set wsPP = ThisWorkbook.Sheets(SHEET_PKG_SURGEONS)
    Set wsPhys = ThisWorkbook.Sheets(SHEET_PHYS_PRIMARY)
    On Error GoTo 0

    If wsSP Is Nothing And wsPP Is Nothing And wsPhys Is Nothing Then
        MsgBox "No payout sheets found. Please generate payout sheets first.", vbExclamation, "Doc Payout"
        GoTo DPCleanup
    End If

    ' ---- Colour constants ----
    Dim COL_DOCHDR  As Long: COL_DOCHDR = RGB(0, 176, 240)
    Dim COL_SECHDR  As Long: COL_SECHDR = CLR_SEC_HDR
    Dim COL_COLHDR  As Long: COL_COLHDR = RGB(255, 192, 0)
    Dim COL_BLUE    As Long: COL_BLUE = CLR_SEC_HDR
    Dim COL_YELLOW  As Long: COL_YELLOW = CLR_ROW_HDR
    Dim COL_ORANGE  As Long: COL_ORANGE = CLR_SUMMARY

    ' ---- Row array for each data entry ----
    ' 0=DocName 1=UHID 2=PatName 3=Details 4=BedType
    ' 5=DischargeDate 6=Amount 7=Payor 8=LOS 9=AdmDoc
    Dim dictSurg  As Object: Set dictSurg = CreateObject("Scripting.Dictionary"): dictSurg.CompareMode = 1
    Dim dictProc  As Object: Set dictProc = CreateObject("Scripting.Dictionary"): dictProc.CompareMode = 1
    Dim dictIPD   As Object: Set dictIPD = CreateObject("Scripting.Dictionary"): dictIPD.CompareMode = 1

    Dim i As Long, lastR As Long
    Dim rowColor As Long, inSection As String, secLabel As String
    Dim docName As String, amt As Double, payor As String

    ' =============================================
    ' READ SURGEON PAYOUTS
    ' OPTIMISATION: wsSP read into spArr once — one COM call replaces
    ' ~(lastR × 10) per-cell reads + one Interior.Color read per row.
    ' Section headers detected by value (col 1 = known banner text,
    ' col 6 blank).  Yellow/orange rows already skipped by docName="" guard.
    ' Main:       Amount=col 10(J/FinalDocShare), BedType=col 17(Q), LOS=col 19(S), Company=col 20(T)
    ' =============================================
    If Not wsSP Is Nothing Then
        lastR = wsSP.Cells(wsSP.Rows.Count, 2).End(xlUp).Row
        Dim spLastCol As Long: spLastCol = wsSP.Cells(1, wsSP.Columns.Count).End(xlToLeft).Column
        Dim spArr As Variant
        spArr = wsSP.Range(wsSP.Cells(1, 1), wsSP.Cells(lastR, spLastCol)).Value
        inSection = ""
        For i = 1 To lastR
            Dim spC6 As String: spC6 = Trim(CStr(spArr(i, 6)))
            If spC6 = "" Then
                Dim spC1 As String: spC1 = Trim(UCase(CStr(spArr(i, 1))))
                Select Case spC1
                    Case "SURGEON PAYOUTS", "ASST. SURGEON PAYOUTS": inSection = "SPMAIN"
                    Case "CONSULTATIONS PAYOUT":                      inSection = "SPCONSULT"
                    Case "PROCEDURES":                                 inSection = "SPPROC"
                End Select
                GoTo NextSPRow
            End If
            If inSection = "" Then GoTo NextSPRow
            docName = spC6
            If inSection = "SPMAIN" Then
                amt = val(spArr(i, 10))
                If amt = 0 Then GoTo NextSPRow
                Dim compSP As String: compSP = Trim(CStr(spArr(i, 20)))
                Dim spRd(9) As Variant
                spRd(0) = docName: spRd(1) = Trim(CStr(spArr(i, 2)))
                spRd(2) = Trim(CStr(spArr(i, 5))): spRd(3) = Trim(CStr(spArr(i, 8)))
                spRd(4) = Trim(CStr(spArr(i, 17))): spRd(5) = spArr(i, 4)
                spRd(6) = amt: spRd(7) = IIf(compSP = "", "Self-Pay", compSP)
                spRd(8) = val(spArr(i, 19)): spRd(9) = Trim(CStr(spArr(i, 7)))
                If Not dictSurg.exists(docName) Then dictSurg.Add docName, New Collection
                dictSurg(docName).Add spRd
            ElseIf inSection = "SPPROC" Then
                amt = val(spArr(i, 10))
                If amt = 0 Then GoTo NextSPRow
                Dim compSPP As String: compSPP = Trim(CStr(spArr(i, 20)))
                Dim spPRd(9) As Variant
                spPRd(0) = docName: spPRd(1) = Trim(CStr(spArr(i, 2)))
                spPRd(2) = Trim(CStr(spArr(i, 5))): spPRd(3) = Trim(CStr(spArr(i, 8)))
                spPRd(4) = Trim(CStr(spArr(i, 17))): spPRd(5) = spArr(i, 4)
                spPRd(6) = amt: spPRd(7) = IIf(compSPP = "", "Self-Pay", compSPP)
                spPRd(8) = val(spArr(i, 19)): spPRd(9) = Trim(CStr(spArr(i, 7)))
                If Not dictProc.exists(docName) Then dictProc.Add docName, New Collection
                dictProc(docName).Add spPRd
            ElseIf inSection = "SPCONSULT" Then
                amt = val(spArr(i, 10))
                If amt = 0 Then GoTo NextSPRow
                Dim spCAdmDoc As String: spCAdmDoc = Trim(CStr(spArr(i, 7)))
                If UCase(docName) = UCase(spCAdmDoc) Then GoTo NextSPRow
                Dim spCComp As String: spCComp = Trim(CStr(spArr(i, 20)))
                Dim spCRd(9) As Variant
                spCRd(0) = docName: spCRd(1) = Trim(CStr(spArr(i, 2)))
                spCRd(2) = Trim(CStr(spArr(i, 5))): spCRd(3) = Trim(CStr(spArr(i, 8)))
                spCRd(4) = Trim(CStr(spArr(i, 17))): spCRd(5) = spArr(i, 4)
                spCRd(6) = amt: spCRd(7) = IIf(spCComp = "", "Self-Pay", spCComp)
                spCRd(8) = val(spArr(i, 19)): spCRd(9) = spCAdmDoc
                If Not dictIPD.exists(docName) Then dictIPD.Add docName, New Collection
                dictIPD(docName).Add spCRd
            End If
NextSPRow:
        Next i
    End If

    ' =============================================
    ' READ PACKAGE PAYOUTS
    ' OPTIMISATION: wsPP read into ppArr once.
    ' Main:       Amount=col 10(J/FinalDocShare), BedType=col 13(M), SurgLevel=col 14(N)(skip), LOS=col 15(O), Company=col 16(P)
    ' Procedures: Amount=col 10(J/FinalDocShare), BedType=col 12(L), SurgLevel=col 13(M)(skip), LOS=col 14(N), Company=col 15(O)
    ' =============================================
    If Not wsPP Is Nothing Then
        lastR = wsPP.Cells(wsPP.Rows.Count, 2).End(xlUp).Row
        Dim ppLastCol As Long: ppLastCol = wsPP.Cells(1, wsPP.Columns.Count).End(xlToLeft).Column
        Dim ppArr As Variant
        ppArr = wsPP.Range(wsPP.Cells(1, 1), wsPP.Cells(lastR, ppLastCol)).Value
        inSection = ""
        For i = 1 To lastR
            Dim ppC6 As String: ppC6 = Trim(CStr(ppArr(i, 6)))
            If ppC6 = "" Then
                Dim ppC1 As String: ppC1 = Trim(UCase(CStr(ppArr(i, 1))))
                Select Case ppC1
                    Case "PACKAGE PAYOUTS", "HOSPITAL PACKAGE & MTP": inSection = "PPMAIN"
                    Case "PROCEDURES":                                 inSection = "PPPROC"
                End Select
                GoTo NextPPRow
            End If
            If inSection = "" Then GoTo NextPPRow
            docName = ppC6
            Dim ppRd(9) As Variant
            ppRd(0) = docName: ppRd(1) = Trim(CStr(ppArr(i, 2)))
            ppRd(9) = Trim(CStr(ppArr(i, 7)))
            If inSection = "PPMAIN" Then
                amt = val(ppArr(i, 10))
                If amt = 0 Then GoTo NextPPRow
                Dim compPPM As String: compPPM = Trim(CStr(ppArr(i, 16)))
                ppRd(2) = Trim(CStr(ppArr(i, 5))): ppRd(3) = Trim(CStr(ppArr(i, 8)))
                ppRd(4) = Trim(CStr(ppArr(i, 13))): ppRd(5) = ppArr(i, 4)
                ppRd(6) = amt: ppRd(7) = IIf(compPPM = "", "Self-Pay", compPPM)
                ppRd(8) = val(ppArr(i, 15))
                If Not dictSurg.exists(docName) Then dictSurg.Add docName, New Collection
                dictSurg(docName).Add ppRd
            ElseIf inSection = "PPPROC" Then
                amt = val(ppArr(i, 10))
                If amt = 0 Then GoTo NextPPRow
                Dim compPPP As String: compPPP = Trim(CStr(ppArr(i, 15)))
                ppRd(2) = Trim(CStr(ppArr(i, 5))): ppRd(3) = Trim(CStr(ppArr(i, 8)))
                ppRd(4) = Trim(CStr(ppArr(i, 12))): ppRd(5) = ppArr(i, 4)
                ppRd(6) = amt: ppRd(7) = IIf(compPPP = "", "Self-Pay", compPPP)
                ppRd(8) = val(ppArr(i, 14))
                If Not dictProc.exists(docName) Then dictProc.Add docName, New Collection
                dictProc(docName).Add ppRd
            End If
NextPPRow:
        Next i
    End If

    ' =============================================
    ' READ PHYSICIAN PAYOUTS + CROSS VISITS
    ' OPTIMISATION: wsPhys read into phArr once — used for both
    ' the main/procedures loop and the cross visits loop below.
    ' Main:       Amount=col 17(Q), BedType=col 19(S), LOS=col 20(T), Company=col 21(U)
    ' Procedures: Amount=col 9(I),  BedType=col 19(S), LOS=col 20(T), Company=col 21(U)
    ' =============================================
    Dim phArr As Variant
    If Not wsPhys Is Nothing Then
        lastR = wsPhys.Cells(wsPhys.Rows.Count, 2).End(xlUp).Row
        Dim phLastCol As Long: phLastCol = wsPhys.Cells(1, wsPhys.Columns.Count).End(xlToLeft).Column
        phArr = wsPhys.Range(wsPhys.Cells(1, 1), wsPhys.Cells(lastR, phLastCol)).Value
        inSection = ""
        For i = 1 To lastR
            Dim phC6 As String: phC6 = Trim(CStr(phArr(i, 6)))
            If phC6 = "" Then
                Dim phC1 As String: phC1 = Trim(UCase(CStr(phArr(i, 1))))
                Select Case phC1
                    Case "PHYSICIAN PAYOUTS", "PHYS.PRIMARY": inSection = "PHYSMAIN"
                    Case "PROCEDURES":        inSection = "PHYSPROC" ' kept for backward compat
                End Select
                GoTo NextPhysRow
            End If
            If inSection = "" Then GoTo NextPhysRow
            docName = phC6
            Dim phRd(9) As Variant
            phRd(0) = docName: phRd(1) = Trim(CStr(phArr(i, 2)))
            phRd(2) = Trim(CStr(phArr(i, 5))): phRd(4) = Trim(CStr(phArr(i, 22)))
            phRd(5) = phArr(i, 4): phRd(8) = val(phArr(i, 23))
            Dim compPH As String: compPH = Trim(CStr(phArr(i, 24)))
            phRd(7) = IIf(compPH = "", "Self-Pay", compPH)
            phRd(9) = Trim(CStr(phArr(i, 7)))
            If inSection = "PHYSMAIN" Then
                amt = val(phArr(i, 18))
                If amt = 0 Then GoTo NextPhysRow
                phRd(3) = "Medical Management": phRd(6) = amt
                If Not dictSurg.exists(docName) Then dictSurg.Add docName, New Collection
                dictSurg(docName).Add phRd
            ElseIf inSection = "PHYSPROC" Then
                amt = val(phArr(i, 10))
                If amt = 0 Then GoTo NextPhysRow
                phRd(3) = Trim(CStr(phArr(i, 8))): phRd(6) = amt
                If Not dictProc.exists(docName) Then dictProc.Add docName, New Collection
                dictProc(docName).Add phRd
            End If
NextPhysRow:
        Next i

        ' =============================================
        ' READ PHYSICIAN PAYOUTS - CROSS VISITS
        ' Now reads from separate SHEET_PHYS_CROSSVISITS.
        ' New layout: col 6=Consultant col 7=AdmDoc col 8=System col 9=Final(amt)
        '             col 10=BedType col 11=LOS col 12=Company
        ' =============================================
    End If

    Dim wsCVSheet As Worksheet
    On Error Resume Next
    Set wsCVSheet = ThisWorkbook.Sheets(SHEET_PHYS_CROSSVISITS)
    On Error GoTo 0
    If Not wsCVSheet Is Nothing Then
        Dim cvLastR As Long: cvLastR = wsCVSheet.Cells(wsCVSheet.Rows.Count, 2).End(xlUp).Row
        Dim cvLastCol As Long: cvLastCol = wsCVSheet.Cells(1, wsCVSheet.Columns.Count).End(xlToLeft).Column
        Dim cvArr As Variant
        cvArr = wsCVSheet.Range(wsCVSheet.Cells(1, 1), wsCVSheet.Cells(cvLastR, cvLastCol)).Value
        For i = 2 To cvLastR
            Dim cvDocName As String: cvDocName = Trim(CStr(cvArr(i, 6)))
            If cvDocName = "" Then GoTo NextPhCVRow
            Dim cvAdmDocDP As String: cvAdmDocDP = Trim(CStr(cvArr(i, 7)))
            If UCase(cvDocName) = UCase(cvAdmDocDP) Then GoTo NextPhCVRow
            Dim cvAmtDP As Double: cvAmtDP = val(cvArr(i, 9))  ' I = Final Doc Share
            If cvAmtDP = 0 Then GoTo NextPhCVRow
            Dim cvCompDP As String: cvCompDP = Trim(CStr(cvArr(i, 12)))  ' L = Company
            Dim cvRd(9) As Variant
            cvRd(0) = cvDocName: cvRd(1) = Trim(CStr(cvArr(i, 2)))
            cvRd(2) = Trim(CStr(cvArr(i, 5))): cvRd(3) = "Medical Management"
            cvRd(4) = Trim(CStr(cvArr(i, 10))): cvRd(5) = cvArr(i, 4)  ' J = BedType
            cvRd(6) = cvAmtDP: cvRd(7) = IIf(cvCompDP = "", "Self-Pay", cvCompDP)
            cvRd(8) = val(cvArr(i, 11)): cvRd(9) = cvAdmDocDP  ' K = LOS
            If Not dictIPD.exists(cvDocName) Then dictIPD.Add cvDocName, New Collection
            dictIPD(cvDocName).Add cvRd
NextPhCVRow:
        Next i
    End If

    ' =============================================
    ' READ PHYSICIAN PAYOUTS - PROCEDURES
    ' Now reads from separate SHEET_PHYS_PROC.
    ' New layout: col 6=Doctor col 7=AdmDoc col 8=Procedure col 9=ProcCharges
    '             col 10=Final Doc Share(amt) col 11=BedType col 12=LOS col 13=Company
    ' =============================================
    Dim wsProcSheet As Worksheet
    On Error Resume Next
    Set wsProcSheet = ThisWorkbook.Sheets(SHEET_PHYS_PROC)
    On Error GoTo 0
    If Not wsProcSheet Is Nothing Then
        Dim phprLastR As Long: phprLastR = wsProcSheet.Cells(wsProcSheet.Rows.Count, 2).End(xlUp).Row
        Dim phprLastCol As Long: phprLastCol = wsProcSheet.Cells(1, wsProcSheet.Columns.Count).End(xlToLeft).Column
        Dim phprArr As Variant
        phprArr = wsProcSheet.Range(wsProcSheet.Cells(1, 1), wsProcSheet.Cells(phprLastR, phprLastCol)).Value
        For i = 2 To phprLastR
            Dim phprDoc As String: phprDoc = Trim(CStr(phprArr(i, 6)))
            If phprDoc = "" Then GoTo NextPhProcRow
            Dim phprAmt As Double: phprAmt = val(phprArr(i, 10))  ' J = Final Doc Share
            If phprAmt = 0 Then GoTo NextPhProcRow
            Dim phprComp As String: phprComp = Trim(CStr(phprArr(i, 13)))  ' M = Company
            Dim phprRd(9) As Variant
            phprRd(0) = phprDoc: phprRd(1) = Trim(CStr(phprArr(i, 2)))
            phprRd(2) = Trim(CStr(phprArr(i, 5))): phprRd(3) = Trim(CStr(phprArr(i, 8)))
            phprRd(4) = Trim(CStr(phprArr(i, 11))): phprRd(5) = phprArr(i, 4)  ' K = BedType
            phprRd(6) = phprAmt: phprRd(7) = IIf(phprComp = "", "Self-Pay", phprComp)
            phprRd(8) = val(phprArr(i, 12)): phprRd(9) = Trim(CStr(phprArr(i, 7)))  ' L = LOS
            If Not dictProc.exists(phprDoc) Then dictProc.Add phprDoc, New Collection
            dictProc(phprDoc).Add phprRd
NextPhProcRow:
        Next i
    End If
    Dim dictAllDocs As Object: Set dictAllDocs = CreateObject("Scripting.Dictionary"): dictAllDocs.CompareMode = 1
    Dim dkv As Variant
    For Each dkv In dictSurg.Keys
        If Not dictAllDocs.exists(CStr(dkv)) Then dictAllDocs(CStr(dkv)) = True
    Next dkv
    For Each dkv In dictProc.Keys
        If Not dictAllDocs.exists(CStr(dkv)) Then dictAllDocs(CStr(dkv)) = True
    Next dkv
    For Each dkv In dictIPD.Keys
        If Not dictAllDocs.exists(CStr(dkv)) Then dictAllDocs(CStr(dkv)) = True
    Next dkv

    If dictAllDocs.Count = 0 Then
        MsgBox "No doctor data found. Please generate payout sheets first.", vbExclamation, "Doc Payout"
        GoTo DPCleanup
    End If

    ' ---- Sort doctor names alphabetically by first name ----
    Dim docCount As Long: docCount = dictAllDocs.Count
    Dim docKeys() As String: ReDim docKeys(docCount - 1)
    Dim dkIdx As Long: dkIdx = 0
    For Each dkv In dictAllDocs.Keys
        docKeys(dkIdx) = CStr(dkv): dkIdx = dkIdx + 1
    Next dkv
    ' Bubble sort ascending
    Dim si As Long, sj As Long, sTemp As String
    For si = 0 To docCount - 2
        For sj = 0 To docCount - 2 - si
            If LCase(docKeys(sj)) > LCase(docKeys(sj + 1)) Then
                sTemp = docKeys(sj): docKeys(sj) = docKeys(sj + 1): docKeys(sj + 1) = sTemp
            End If
        Next sj
    Next si

    ' ---- Create / reset Doc Payout sheet ----
    Dim wsDP As Worksheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Doc Payout").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    Set wsDP = ThisWorkbook.Sheets.Add
    wsDP.name = "Doc Payout"

    ' Column layout (B=2 through M=13):
    ' B=Sr.No  C=UHID  D=PatName  E=Details  F=BedType
    ' G=Discharge  H=Amount  I=Admitting Doctor  J=Payor
    ' K=(narrow separator)  L=DocName  M=LOS
    Const DP_START  As Long = 2    ' col B
    Const DP_MAIN   As Long = 9    ' 9 main data cols B-J
    Const DP_SEP    As Long = 1    ' 1 separator col K
    Const DP_META   As Long = 2    ' 2 meta cols L-M
    Const DP_COLS   As Long = 12   ' total B through M

    ' ---- Colour palette ----
    Dim CLR_DOCHDR   As Long: CLR_DOCHDR = RGB(31, 73, 125)      ' Deep navy       - doctor row bg
    Dim CLR_DOCFNT   As Long: CLR_DOCFNT = RGB(255, 255, 255)    ' White           - doctor row font
    Dim CLR_SECHDR   As Long: CLR_SECHDR = RGB(189, 215, 238)    ' Sky blue        - section row bg
    Dim CLR_SECFNT   As Long: CLR_SECFNT = RGB(31, 56, 100)      ' Dark navy       - section row font
    Dim CLR_COLHDR   As Long: CLR_COLHDR = CLR_SEC_HDR     ' Medium blue     - col header bg
    Dim CLR_COLHFNT  As Long: CLR_COLHFNT = RGB(255, 255, 255)   ' White           - col header font
    Dim CLR_SEP      As Long: CLR_SEP = RGB(89, 89, 89)          ' Dark grey       - separator col K
    Dim CLR_META_BG  As Long: CLR_META_BG = RGB(242, 242, 242)   ' Light grey      - L-M bg always
    Dim CLR_EVEN     As Long: CLR_EVEN = RGB(255, 255, 255)      ' White           - even data rows
    Dim CLR_ODD      As Long: CLR_ODD = RGB(235, 241, 250)       ' Very light blue - odd data rows
    Dim CLR_GRID     As Long: CLR_GRID = RGB(180, 180, 180)      ' Mid grey        - cell grid lines

    ' ---- Column headers ----
    Dim dpHdr As Variant
    dpHdr = Array("Sr. No", "UHID", "Patient Name", "Details", "BedType", _
                  "Discharge Date", "Amount", "Admitting Doctor", "Payor", _
                  "", "Doc Name", "LOS")

    ' ---- Helper: apply full grid border to a single cell ----
    ' (called inline below)

    Dim wr As Long: wr = 1

    ' ---- Helper sub to apply thin grid border to a range ----
    ' We'll inline this as a With block

    Dim docIdx As Long
    For docIdx = 0 To docCount - 1
        Dim dpDoc As String: dpDoc = docKeys(docIdx)
        Dim dpDocDisplay As String: dpDocDisplay = "Dr " & ProperCaseDP(dpDoc)

        ' ==============================================
        ' DOCTOR NAME ROW  (B to J filled, K sep, L-M meta bg)
        ' ==============================================
        Dim dc As Long
        For dc = DP_START To DP_START + DP_COLS - 1
            With wsDP.Cells(wr, dc)
                If dc = DP_START Then
                    .Value = dpDocDisplay
                    .Font.Bold = True: .Font.Size = 12
                    .Font.Color = CLR_DOCFNT
                End If
                ' K separator
                If dc = DP_START + 9 Then
                    .Interior.Color = CLR_SEP
                ElseIf dc >= DP_START + 10 Then
                    .Interior.Color = CLR_META_BG
                Else
                    .Interior.Color = CLR_DOCHDR
                    .Font.Color = CLR_DOCFNT
                End If
                .HorizontalAlignment = xlLeft
            End With
        Next dc
        wsDP.Rows(wr).rowHeight = 20
        wr = wr + 1

        ' ==============================================
        ' COLUMN HEADER ROW  (B-J coloured, K sep, L-M meta)
        ' ==============================================
        Dim cH As Long
        For cH = 0 To DP_COLS - 1
            With wsDP.Cells(wr, DP_START + cH)
                .Value = dpHdr(cH)
                .Font.Bold = True: .Font.Size = 9
                .HorizontalAlignment = xlCenter
                If cH = 9 Then
                    .Interior.Color = CLR_SEP
                ElseIf cH >= 10 Then
                    .Interior.Color = CLR_META_BG
                    .Font.Color = CLR_SECFNT
                Else
                    .Interior.Color = CLR_COLHDR
                    .Font.Color = CLR_COLHFNT
                End If
                ' Full grid border on every header cell
                With .Borders
                    .LineStyle = xlContinuous
                    .Color = CLR_GRID
                    .Weight = xlThin
                End With
            End With
        Next cH
        wsDP.Rows(wr).rowHeight = 15
        wr = wr + 1

        ' ==============================================
        ' SECTIONS
        ' ==============================================
        Dim secNames(2) As String
        secNames(0) = "Surgical / Medical Management Admissions"
        secNames(1) = "Procedures"
        secNames(2) = "IPD Cross-Visit Consultations"

        ' Track start row for the combined total across all three sections
        Dim allSecDataStart As Long: allSecDataStart = 0

        Dim secIdx As Long
        For secIdx = 0 To 2
            Dim dataDict As Object
            If secIdx = 0 Then Set dataDict = dictSurg
            If secIdx = 1 Then Set dataDict = dictProc
            If secIdx = 2 Then Set dataDict = dictIPD
            If Not dataDict.exists(dpDoc) Then GoTo NextDocSection

            ' ---- Section label row ----
            For dc = DP_START To DP_START + DP_COLS - 1
                With wsDP.Cells(wr, dc)
                    If dc = DP_START Then
                        .Value = secNames(secIdx)
                        .Font.Bold = True: .Font.Italic = True: .Font.Size = 10
                        .Font.Color = CLR_SECFNT
                        .HorizontalAlignment = xlLeft
                        .IndentLevel = 1
                    End If
                    If dc = DP_START + 9 Then
                        .Interior.Color = CLR_SEP
                    ElseIf dc >= DP_START + 10 Then
                        .Interior.Color = CLR_META_BG
                    Else
                        .Interior.Color = CLR_SECHDR
                    End If
                    .Borders(xlEdgeBottom).LineStyle = xlContinuous
                    .Borders(xlEdgeBottom).Color = CLR_GRID
                    .Borders(xlEdgeBottom).Weight = xlThin
                End With
            Next dc
            wr = wr + 1

            ' ---- Collect & sort rows by discharge date ----
            Dim srcCol As Collection: Set srcCol = dataDict(dpDoc)
            Dim rowCount As Long: rowCount = srcCol.Count
            Dim rdArr() As Variant: ReDim rdArr(rowCount - 1)
            Dim rdi As Long: rdi = 0
            Dim rdItem As Variant
            For Each rdItem In srcCol
                rdArr(rdi) = rdItem: rdi = rdi + 1
            Next rdItem

            Dim ai As Long, aj As Long
            For ai = 0 To rowCount - 2
                For aj = 0 To rowCount - 2 - ai
                    Dim dA As Date, dB As Date
                    On Error Resume Next
                    dA = CDate(rdArr(aj)(5)): dB = CDate(rdArr(aj + 1)(5))
                    On Error GoTo 0
                    If dA > dB Then
                        Dim tmpRd As Variant: tmpRd = rdArr(aj)
                        rdArr(aj) = rdArr(aj + 1): rdArr(aj + 1) = tmpRd
                    End If
                Next aj
            Next ai

            ' Record start of first section that has data for combined total
            If allSecDataStart = 0 Then allSecDataStart = wr

            ' ---- Write data rows ----
            Dim dpSrNo As Long: dpSrNo = 1
            For rdi = 0 To rowCount - 1
                Dim rd As Variant: rd = rdArr(rdi)
                Dim rowBg As Long
                If rdi Mod 2 = 0 Then rowBg = CLR_EVEN Else rowBg = CLR_ODD

                Dim cv As Long
                For cv = DP_START To DP_START + DP_COLS - 1
                    With wsDP.Cells(wr, cv)
                        If cv = DP_START + 9 Then
                            .Interior.Color = CLR_SEP
                        ElseIf cv >= DP_START + 10 Then
                            .Interior.Color = CLR_META_BG
                        Else
                            .Interior.Color = rowBg
                        End If
                        With .Borders
                            .LineStyle = xlContinuous
                            .Color = CLR_GRID
                            .Weight = xlThin
                        End With
                        .Font.Color = RGB(50, 50, 50)
                        .Font.Size = 9
                        ' Bold AdmDoc (col I = DP_START+7) when it differs from DocName,
                        ' or always bold for IPD section (secIdx=2)
                        If cv = DP_START + 7 Then
                            If secIdx = 2 Or _
                               UCase(Trim(CStr(rd(9)))) <> UCase(Trim(CStr(rd(0)))) Then
                                .Font.Bold = True
                            End If
                        End If
                    End With
                Next cv

                wsDP.Cells(wr, DP_START).Value = dpSrNo
                wsDP.Cells(wr, DP_START + 1).Value = rd(1)
                wsDP.Cells(wr, DP_START + 2).Value = ProperCaseDP(CStr(rd(2)))
                wsDP.Cells(wr, DP_START + 3).Value = ProperCaseDP(CStr(rd(3)))
                wsDP.Cells(wr, DP_START + 4).Value = ProperCaseDP(CStr(rd(4)))
                wsDP.Cells(wr, DP_START + 5).Value = rd(5)
                wsDP.Cells(wr, DP_START + 5).NumberFormat = "dd-mmm-yyyy"
                wsDP.Cells(wr, DP_START + 6).Value = Round(val(rd(6)), 0)
                wsDP.Cells(wr, DP_START + 6).NumberFormat = "#,##0"

                ' Admitting Doctor
                wsDP.Cells(wr, DP_START + 7).Value = ProperCaseDP(CStr(rd(9)))

                ' Payor — bold + orange if not Self-Pay (set after value so no reset)
                Dim payorVal As String: payorVal = CStr(rd(7))
                wsDP.Cells(wr, DP_START + 8).Value = payorVal
                If UCase(Trim(payorVal)) <> "SELF-PAY" And Trim(payorVal) <> "" Then
                    wsDP.Cells(wr, DP_START + 8).Font.Bold = True
                    wsDP.Cells(wr, DP_START + 8).Font.Color = RGB(197, 90, 17)
                End If

                wsDP.Cells(wr, DP_START + 10).Value = ProperCaseDP(CStr(rd(0)))
                wsDP.Cells(wr, DP_START + 11).Value = rd(8)

                wsDP.Cells(wr, DP_START).HorizontalAlignment = xlCenter
                wsDP.Cells(wr, DP_START + 6).HorizontalAlignment = xlRight
                wsDP.Cells(wr, DP_START + 11).HorizontalAlignment = xlCenter

                wr = wr + 1: dpSrNo = dpSrNo + 1
            Next rdi

            ' No per-section total — combined total written after all three sections

NextDocSection:
        Next secIdx

        ' ---- Combined total across all three sections ----
        If allSecDataStart > 0 Then
            Dim CLR_TOTAL As Long: CLR_TOTAL = CLR_LOS
            Dim totAmt As Double
            totAmt = Application.Sum(wsDP.Range( _
                wsDP.Cells(allSecDataStart, DP_START + 6), _
                wsDP.Cells(wr - 1, DP_START + 6)))

            Dim tc As Long
            For tc = DP_START To DP_START + DP_COLS - 1
                With wsDP.Cells(wr, tc)
                    If tc = DP_START + 9 Then
                        .Interior.Color = CLR_SEP
                    ElseIf tc >= DP_START + 10 Then
                        .Interior.Color = CLR_META_BG
                    Else
                        .Interior.Color = CLR_TOTAL
                    End If
                    With .Borders
                        .LineStyle = xlContinuous
                        .Color = CLR_GRID
                        .Weight = xlThin
                    End With
                    .Borders(xlEdgeTop).Weight = xlMedium
                    .Borders(xlEdgeTop).Color = RGB(180, 150, 80)
                    .Font.Bold = True
                    .Font.Size = 9
                End With
            Next tc
            wsDP.Cells(wr, DP_START).Value = "Total"
            wsDP.Cells(wr, DP_START + 6).Value = totAmt
            wsDP.Cells(wr, DP_START + 6).NumberFormat = "#,##0"
            wsDP.Cells(wr, DP_START + 6).HorizontalAlignment = xlRight
            wr = wr + 1
        End If

        ' Spacer row
        wsDP.Rows(wr).rowHeight = 6
        wr = wr + 1
    Next docIdx

    ' ---- Column widths ----
    wsDP.Columns(DP_START).ColumnWidth = 5           ' B  Sr.No
    wsDP.Columns(DP_START + 1).ColumnWidth = 10      ' C  UHID
    wsDP.Columns(DP_START + 2).ColumnWidth = 10      ' D  Patient Name
    wsDP.Columns(DP_START + 3).ColumnWidth = 20      ' E  Details
    wsDP.Columns(DP_START + 4).ColumnWidth = 10      ' F  BedType
    wsDP.Columns(DP_START + 5).ColumnWidth = 10      ' G  Discharge Date
    wsDP.Columns(DP_START + 6).ColumnWidth = 10      ' H  Amount
    wsDP.Columns(DP_START + 7).ColumnWidth = 10      ' I  Admitting Doctor
    wsDP.Columns(DP_START + 8).ColumnWidth = 10      ' J  Payor
    wsDP.Columns(DP_START + 9).ColumnWidth = 1.5     ' K  Separator (dark narrow bar)
    wsDP.Columns(DP_START + 10).ColumnWidth = 22     ' L  Doc Name
    wsDP.Columns(DP_START + 11).ColumnWidth = 6      ' M  LOS

    ' Col A hidden
    wsDP.Columns(1).ColumnWidth = 3

    wsDP.Cells(1, 1).Select
    wsDP.Activate

DPCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "Doc Payout created successfully! " & dictAllDocs.Count & " doctor(s) processed.", _
           vbInformation, "Doc Payout"

End Sub



' =====================================================
' DIAGNOSTIC: MISSING HMP BILLS
' =====================================================
Sub DiagnoseMissingHMP()

    Dim wsF As Worksheet
    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0
    If wsF Is Nothing Then MsgBox "FinalClean sheet not found.", vbCritical: Exit Sub

    Dim lastRow As Long: lastRow = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row
    Dim i As Long

    Dim dictSFNZ As Object: Set dictSFNZ = CreateObject("Scripting.Dictionary"): dictSFNZ.CompareMode = 1
    Dim dictPNZ  As Object: Set dictPNZ = CreateObject("Scripting.Dictionary"): dictPNZ.CompareMode = 1
    Dim dictClass As Object
    Set dictClass = ClassifyAllBills(wsF, lastRow, dictSFNZ, dictPNZ)

    Dim dictHMPCandidates As Object
    Set dictHMPCandidates = CreateObject("Scripting.Dictionary"): dictHMPCandidates.CompareMode = 1

    For i = 2 To lastRow
        Dim u As String: u = Trim(CStr(wsF.Cells(i, 1).Value))
        Dim b As String: b = Trim(CStr(wsF.Cells(i, 3).Value))
        If u = "" Then GoTo NextHMPScan
        Dim itemVal As String: itemVal = Trim(UCase(wsF.Cells(i, 9).Value))
        Dim amtVal  As Double: amtVal = val(wsF.Cells(i, 11).Value)
        If (itemVal = ITEM_MTP Or itemVal = ITEM_HOSPITAL_PKG) And amtVal <> 0 Then
            Dim cK As String: cK = u & "|" & b
            If Not dictHMPCandidates.exists(cK) Then
                Dim info(5) As Variant
                info(0) = u: info(1) = b
                info(2) = Trim(wsF.Cells(i, 9).Value)
                info(3) = CStr(dictClass(cK))
                info(4) = Trim(wsF.Cells(i, 2).Value)
                info(5) = wsF.Cells(i, 5).Value
                dictHMPCandidates(cK) = info
            End If
        End If
NextHMPScan:
    Next i

    Dim wsDiag As Worksheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("DIAG_Output").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsDiag = ThisWorkbook.Sheets.Add
    wsDiag.name = "DIAG_Output"

    wsDiag.Cells(1, 1).Value = "UHID":          wsDiag.Cells(1, 2).Value = "Bill No"
    wsDiag.Cells(1, 3).Value = "Patient Name":  wsDiag.Cells(1, 4).Value = "Discharge Date"
    wsDiag.Cells(1, 5).Value = "ItemName":      wsDiag.Cells(1, 6).Value = "Classification"
    wsDiag.Cells(1, 7).Value = "In HMP Section?"
    With wsDiag.Range("A1:G1"): .Font.Bold = True: .Interior.Color = CLR_ROW_HDR: End With

    Dim wr As Long: wr = 2
    Dim totalCount As Long: totalCount = 0
    Dim missingCount As Long: missingCount = 0

    Dim bk As Variant
    For Each bk In dictHMPCandidates.Keys
        Dim inf As Variant: inf = dictHMPCandidates(bk)
        Dim cls As String: cls = CStr(inf(3))
        Dim inHMP As String: inHMP = IIf(cls = BCLASS_HMP, "YES", "NO - routed to " & cls)
        wsDiag.Cells(wr, 1).Value = inf(0): wsDiag.Cells(wr, 2).Value = inf(1)
        wsDiag.Cells(wr, 4).Value = inf(4): wsDiag.Cells(wr, 5).Value = inf(5)
        wsDiag.Cells(wr, 5).NumberFormat = "dd-mmm-yyyy"
        wsDiag.Cells(wr, 6).Value = inf(2): wsDiag.Cells(wr, 7).Value = cls
        wsDiag.Cells(wr, 8).Value = inHMP
        If cls <> BCLASS_HMP Then wsDiag.Rows(wr).Interior.Color = RGB(255, 199, 206): missingCount = missingCount + 1
        wr = wr + 1: totalCount = totalCount + 1
    Next bk

    wsDiag.Columns.AutoFit
    wsDiag.Activate

    MsgBox "Total MTP/Hospital Package bills : " & totalCount & vbNewLine & _
           "Correctly in HMP section         : " & (totalCount - missingCount) & vbNewLine & _
           "MISSING from HMP section         : " & missingCount, _
           vbInformation, "HMP Missing Bills Diagnostic"

End Sub
' =====================================================
' DIAGNOSTIC: FULL COVERAGE CHECK
' =====================================================
Sub DiagnoseCoverage()

    Dim wsF As Worksheet
    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0
    If wsF Is Nothing Then MsgBox "FinalClean sheet not found.", vbCritical: Exit Sub

    Dim lastRow As Long: lastRow = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row

    Dim dictSFNZ As Object: Set dictSFNZ = CreateObject("Scripting.Dictionary"): dictSFNZ.CompareMode = 1
    Dim dictPNZ  As Object: Set dictPNZ = CreateObject("Scripting.Dictionary"): dictPNZ.CompareMode = 1
    Dim dictClass As Object
    Set dictClass = ClassifyAllBills(wsF, lastRow, dictSFNZ, dictPNZ)

    Dim dictAllBills As Object
    Set dictAllBills = CreateObject("Scripting.Dictionary"): dictAllBills.CompareMode = 1
    Dim i As Long

    For i = 2 To lastRow
        Dim u As String: u = Trim(CStr(wsF.Cells(i, 1).Value))
        Dim b As String: b = Trim(CStr(wsF.Cells(i, 3).Value))
        If u = "" Then GoTo NextCovRow
        Dim bk As String: bk = u & "|" & b
        If Not dictAllBills.exists(bk) Then
            Dim binfo(3) As Variant
            binfo(0) = u: binfo(1) = b
            binfo(2) = Trim(wsF.Cells(i, 2).Value)
            binfo(3) = wsF.Cells(i, 5).Value
            dictAllBills(bk) = binfo
        End If
NextCovRow:
    Next i

    Dim wsDiag As Worksheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("DIAG_Output").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsDiag = ThisWorkbook.Sheets.Add
    wsDiag.name = "DIAG_Output"

    wsDiag.Cells(1, 1).Value = "UHID":           wsDiag.Cells(1, 2).Value = "Bill No"
    wsDiag.Cells(1, 3).Value = "Patient Name":   wsDiag.Cells(1, 4).Value = "Discharge Date"
    wsDiag.Cells(1, 5).Value = "Classification": wsDiag.Cells(1, 6).Value = "Routes To"
    With wsDiag.Range("A1:F1"): .Font.Bold = True: .Interior.Color = CLR_ROW_HDR: End With

    Dim wr As Long: wr = 2
    Dim cntSP As Long, cntPP As Long, cntHMP As Long, cntPH As Long, cntED As Long, cntUnknown As Long

    Dim bkv As Variant
    For Each bkv In dictAllBills.Keys
        Dim inf As Variant: inf = dictAllBills(bkv)
        Dim cls As String: cls = CStr(dictClass(CStr(bkv)))
        Dim routesTo As String
        Select Case cls
            Case BCLASS_SP:  routesTo = SHEET_SURGEON:              cntSP = cntSP + 1
            Case BCLASS_PP:  routesTo = SHEET_PACKAGE:              cntPP = cntPP + 1
            Case BCLASS_HMP: routesTo = "Hospital Package & MTP":   cntHMP = cntHMP + 1
            Case BCLASS_PH:  routesTo = SHEET_PHYSICIAN:            cntPH = cntPH + 1
            Case BCLASS_ED:  routesTo = "ED Bills (Casualty)":      cntED = cntED + 1
            Case Else:       routesTo = "*** NOT COVERED ***":       cntUnknown = cntUnknown + 1
        End Select

        wsDiag.Cells(wr, 1).Value = inf(0): wsDiag.Cells(wr, 2).Value = inf(1)
        wsDiag.Cells(wr, 4).Value = inf(2): wsDiag.Cells(wr, 5).Value = inf(3)
        wsDiag.Cells(wr, 5).NumberFormat = "dd-mmm-yyyy"
        wsDiag.Cells(wr, 6).Value = cls:    wsDiag.Cells(wr, 7).Value = routesTo

        ' Diagnostic row colours — unique to this sheet, not reused elsewhere
        Select Case cls
            Case BCLASS_SP:  wsDiag.Rows(wr).Interior.Color = RGB(226, 239, 218)  ' light green
            Case BCLASS_PP:  wsDiag.Rows(wr).Interior.Color = CLR_ROW_HDR
            Case BCLASS_HMP: wsDiag.Rows(wr).Interior.Color = RGB(252, 228, 214)  ' light orange
            Case BCLASS_PH:  wsDiag.Rows(wr).Interior.Color = CLR_ANLY_HDR
            Case BCLASS_ED:  wsDiag.Rows(wr).Interior.Color = RGB(234, 209, 220)  ' light pink
            Case Else:       wsDiag.Rows(wr).Interior.Color = RGB(255, 199, 206)  ' red
        End Select
        wr = wr + 1
    Next bkv

    wr = wr + 1
    wsDiag.Cells(wr, 1).Value = "SUMMARY": wsDiag.Cells(wr, 1).Font.Bold = True: wr = wr + 1
    wsDiag.Cells(wr, 1).Value = "Surgeon Payouts (SP)":     wsDiag.Cells(wr, 2).Value = cntSP:      wr = wr + 1
    wsDiag.Cells(wr, 1).Value = "Package Payouts (PP)":     wsDiag.Cells(wr, 2).Value = cntPP:      wr = wr + 1
    wsDiag.Cells(wr, 1).Value = "Hospital Pkg & MTP (HMP)": wsDiag.Cells(wr, 2).Value = cntHMP:     wr = wr + 1
    wsDiag.Cells(wr, 1).Value = "Physician Payouts (PH)":   wsDiag.Cells(wr, 2).Value = cntPH:      wr = wr + 1
    wsDiag.Cells(wr, 1).Value = "ED Bills - Casualty (ED)": wsDiag.Cells(wr, 2).Value = cntED:      wr = wr + 1
    wsDiag.Cells(wr, 1).Value = "NOT COVERED (error)":      wsDiag.Cells(wr, 2).Value = cntUnknown: wr = wr + 1
    wsDiag.Cells(wr, 1).Value = "TOTAL":                    wsDiag.Cells(wr, 2).Value = dictAllBills.Count

    wsDiag.Columns.AutoFit
    wsDiag.Activate

    Dim msg As String
    msg = "Total unique UHID+BillNo : " & dictAllBills.Count & vbNewLine & vbNewLine & _
          "SP  : " & cntSP & vbNewLine & "PP  : " & cntPP & vbNewLine & _
          "HMP : " & cntHMP & vbNewLine & "PH  : " & cntPH & vbNewLine & _
          "ED  : " & cntED & vbNewLine & "ERR : " & cntUnknown

    If cntUnknown > 0 Then
        MsgBox msg & vbNewLine & vbNewLine & "WARNING: " & cntUnknown & " bills not covered!", _
               vbCritical, "Coverage Diagnostic"
    Else
        MsgBox msg & vbNewLine & vbNewLine & "All bills are covered.", vbInformation, "Coverage Diagnostic"
    End If

End Sub
' =====================================================
' DIAGNOSTIC: TRACE SUM FOR A SPECIFIC UHID + BILL NO
' =====================================================
Sub DiagnoseBillSum()

    Dim TARGET_UHID As String
    Dim TARGET_BILL As String

    TARGET_UHID = Trim(InputBox("Enter UHID to diagnose:", "Bill Diagnostic", ""))
    If TARGET_UHID = "" Then Exit Sub

    TARGET_BILL = Trim(InputBox("Enter Bill No to diagnose:", "Bill Diagnostic", ""))
    If TARGET_BILL = "" Then Exit Sub

    Dim wsF As Worksheet
    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0
    If wsF Is Nothing Then MsgBox "FinalClean sheet not found.", vbCritical: Exit Sub

    Dim lastRow  As Long: lastRow = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row
    Dim rowCount As Long: rowCount = 0
    Dim total    As Double: total = 0
    Dim summaryK As Double: summaryK = 0
    Dim i        As Long

    Dim lines(10000) As String
    Dim lc As Long: lc = 0

    lines(lc) = "Row | Orange? | SubDept (F) | Service (G) | Item (I) | K Value | Running Total"
    lc = lc + 1
    lines(lc) = String(100, "-"): lc = lc + 1

    For i = 2 To lastRow
        Dim u As String: u = Trim(CStr(wsF.Cells(i, 1).Value))
        Dim b As String: b = Trim(CStr(wsF.Cells(i, 3).Value))
        If u = TARGET_UHID And b = TARGET_BILL Then
            Dim isOrng As Boolean: isOrng = (wsF.Cells(i, 1).Interior.Color = CLR_SUMMARY)
            Dim kRaw As Variant: kRaw = wsF.Cells(i, "K").Value
            Dim kStr As String: kStr = CStr(kRaw)
            If isOrng Then
                summaryK = val(kStr)
                lines(lc) = i & " | SUMMARY | | | | K=" & kStr: lc = lc + 1
            Else
                If IsNumeric(kRaw) Then
                    total = total + CDbl(kRaw)
                    lines(lc) = i & " | data | " & Trim(wsF.Cells(i, 6).Value) & " | " & _
                        Trim(wsF.Cells(i, 7).Value) & " | " & Trim(wsF.Cells(i, 9).Value) & _
                        " | " & kStr & " | running=" & total
                Else
                    lines(lc) = i & " | data | " & Trim(wsF.Cells(i, 6).Value) & " | " & _
                        Trim(wsF.Cells(i, 7).Value) & " | " & Trim(wsF.Cells(i, 9).Value) & _
                        " | *** BLANK / NON-NUMERIC K ***"
                End If
                lc = lc + 1: rowCount = rowCount + 1
            End If
        End If
    Next i

    lc = lc + 1
    lines(lc) = String(100, "-"):                            lc = lc + 1
    lines(lc) = "Data rows found  : " & rowCount:           lc = lc + 1
    lines(lc) = "Manual sum total : " & total:              lc = lc + 1
    lines(lc) = "Orange row K val : " & summaryK:           lc = lc + 1
    lines(lc) = "Difference       : " & (total - summaryK): lc = lc + 1

    Dim wsDiag As Worksheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("DIAG_Output").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsDiag = ThisWorkbook.Sheets.Add
    wsDiag.name = "DIAG_Output"

    Dim r As Long
    For r = 0 To lc - 1: wsDiag.Cells(r + 1, 1).Value = lines(r): Next r
    wsDiag.Columns(1).ColumnWidth = 150
    wsDiag.Activate

    MsgBox "Diagnostic complete." & vbNewLine & vbNewLine & _
           "Data rows : " & rowCount & vbNewLine & _
           "Sum       : " & total & vbNewLine & _
           "Orange K  : " & summaryK & vbNewLine & _
           "Diff      : " & (total - summaryK), _
           vbInformation, "Bill Diagnostic - " & TARGET_UHID & " / " & TARGET_BILL

End Sub
' =====================================================
' SINGLE SHEET
'
' Reads unique UHID+BillNo data rows from all 14 payout
' sheets and writes them to a single "SingleSheet" sheet.
'
' Output columns:
'   A=Sr.No  B=UHID  C=Bill No  D=Discharge Date
'   E=Patient Name  F=Performing Doctor  G=Admitting Doctor
'   H=Surgery Name  I=Type (source sheet name)
'   J=Final Doc Share  K=Net Amount
'
' One entry per unique UHID+BillNo per source sheet.
' Total rows and Net Amount excluded (orange summary rows).
' A duplicate UHID+BillNo from different sheets = separate rows.
' =====================================================
Sub CreateSingleSheet()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' Delete and recreate SingleSheet
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("SingleSheet").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Dim wsSS As Worksheet
    Set wsSS = ThisWorkbook.Sheets.Add
    wsSS.name = "SingleSheet"
    wsSS.Tab.Color = GetSpecialtySheetTabColor("SingleSheet", GetCurrentHospitalSystem())

    ' Write headers
    Dim hdr As Variant
    hdr = GetSpecialtySheetHeaders("SingleSheet", GetCurrentHospitalSystem())
    Dim c As Long
    For c = 0 To UBound(hdr)
        wsSS.Cells(1, c + 1).Value = hdr(c)
        wsSS.Cells(1, c + 1).Font.Bold = True
        wsSS.Cells(1, c + 1).Interior.Color = RGB(68, 114, 196)
        wsSS.Cells(1, c + 1).Font.Color = RGB(255, 255, 255)
    Next c

    Dim outRow As Long: outRow = 2
    Dim srNo As Long: srNo = 1

    ' ---- Helper: write one row to SingleSheet ----
    ' Params: UHID, Bill, Disc, Pat, PerfDoc, AdmDoc, SurgName, TypeName, FinalDS, NetAmt

    ' =============================================
    ' SHEET DEFINITIONS
    ' For each sheet: name, and column indices for
    ' UHID(u) Bill(b) Disc(d) Pat(p) PerfDoc(f) AdmDoc(g) SurgName(h) FinalDS(j) NetAmt(k)
    ' 0=not present
    ' Multi-section sheets are scanned for data rows
    ' by checking col 6 (Performing Doctor) is non-blank
    ' and the row is not a section banner or total row.
    ' =============================================

    ' Each entry: Array(sheetName, u, b, d, p, f, g, h, j, k)
    Dim sheetDefs(13) As Variant
    ' Each entry: Array(sheetName, u=UHID, ipno=3, b=BillNo, d=Disc, p=Pat, f=PerfDoc, g=AdmDoc, h=SurgName, j=FinalDS, k=NetAmt)
    ' Builtup Surgeons   (36 cols): FinalDS=11, NetAmt=15
    sheetDefs(0) = Array(SHEET_BLDUP_SURGEONS, 2, 3, 4, 5, 6, 7, 8, 9, 11, 15)
    ' Builtup Asst.Surg  (19 cols): FinalDS=11, NetAmt=12
    sheetDefs(1) = Array(SHEET_BLDUP_ASST, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12)
    ' Builtup Consult    (19 cols): FinalDS=11, NetAmt=12
    sheetDefs(2) = Array(SHEET_BLDUP_CONSULT, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12)
    ' Builtup Procedures (19 cols): FinalDS=11, NetAmt=12, SurgName col=9 (Procedure)
    sheetDefs(3) = Array(SHEET_BLDUP_PROC, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12)
    ' Builtup Anaesth    (19 cols): FinalDS=11, NetAmt=12
    sheetDefs(4) = Array(SHEET_BLDUP_ANA, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12)
    ' Pkg Surgeons       (33 cols): FinalDS=11, NetAmt=13
    sheetDefs(5) = Array(SHEET_PKG_SURGEONS, 2, 3, 4, 5, 6, 7, 8, 9, 11, 13)
    ' Pkg MTP            (33 cols): FinalDS=11, NetAmt=13
    sheetDefs(6) = Array(SHEET_PKG_MTP, 2, 3, 4, 5, 6, 7, 8, 9, 11, 13)
    ' Pkg Procedures     (17 cols): FinalDS=11, NetAmt=12
    sheetDefs(7) = Array(SHEET_PKG_PROC, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12)
    ' Casualty           (16 cols): FinalDS=11, NetAmt=12
    sheetDefs(8) = Array(SHEET_CASUALTY, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12)
    ' IPD Radio          (16 cols): FinalDS=11, NetAmt=12, SurgName=9 (Procedure)
    sheetDefs(9) = Array(SHEET_IPD_RADIO, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12)
    ' IVF                (14 cols): PerfDoc=7, AdmDoc=0, SurgName=8, FinalDS=12(Pri)+14(Asst), NetAmt=9
    sheetDefs(10) = Array(SHEET_IVF, 2, 3, 4, 5, 6, 7, 0, 8, 12, 9)
    ' Phys.Primary       (25 cols): FinalDS=19, NetAmt=16, SurgName=0
    sheetDefs(11) = Array(SHEET_PHYS_PRIMARY, 2, 3, 4, 5, 6, 7, 8, 0, 19, 16)
    ' Phys.CrossVisits   (14 cols): FinalDS=10, NetAmt=0, SurgName=0
    sheetDefs(12) = Array(SHEET_PHYS_CROSSVISITS, 2, 3, 4, 5, 6, 7, 8, 0, 10, 0)
    ' Phys.Procedures    (14 cols): FinalDS=11, NetAmt=0, SurgName=9(Procedure)
    sheetDefs(13) = Array(SHEET_PHYS_PROC, 2, 3, 4, 5, 6, 7, 8, 9, 11, 0)

    Dim sd As Long
    For sd = 0 To 13

        Dim def As Variant: def = sheetDefs(sd)
        Dim shNm As String: shNm = CStr(def(0))

        Dim wsSrc As Worksheet
        On Error Resume Next
        Set wsSrc = ThisWorkbook.Sheets(shNm)
        On Error GoTo 0
        If wsSrc Is Nothing Then GoTo NextSheet

        Dim lastR As Long
        lastR = wsSrc.Cells(wsSrc.Rows.Count, 2).End(xlUp).Row
        If lastR < 2 Then GoTo NextSheet   ' row 1=header, no data

        ' Read sheet into array — one COM call
        Dim lastC As Long: lastC = wsSrc.Cells(1, wsSrc.Columns.Count).End(xlToLeft).Column
        Dim srcArr As Variant
        srcArr = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastR, lastC)).Value

        Dim cU  As Long: cU = CLng(def(1))    ' UHID
        Dim cIP As Long: cIP = CLng(def(2))   ' IPNo
        Dim cB  As Long: cB = CLng(def(3))    ' Bill No
        Dim cD  As Long: cD = CLng(def(4))    ' Discharge Date
        Dim cP  As Long: cP = CLng(def(5))    ' Patient Name
        Dim cF  As Long: cF = CLng(def(6))    ' Performing Doctor
        Dim cG  As Long: cG = CLng(def(7))    ' Admitting Doctor
        Dim cH  As Long: cH = CLng(def(8))    ' Surgery/Procedure Name
        Dim cJ  As Long: cJ = CLng(def(9))    ' Final Doc Share
        Dim cK  As Long: cK = CLng(def(10))   ' Net Amount

        ' Track UHID+BillNo already written from this sheet
        Dim dictSeen As Object
        Set dictSeen = CreateObject("Scripting.Dictionary")
        dictSeen.CompareMode = 1

        Dim r As Long
        For r = 2 To lastR   ' row 1 = col headers; data starts at row 2

            ' Skip the column header row (col 1 = "Sr.No") and banner rows (col 2 blank)
            Dim col1Chk As String: col1Chk = Trim(CStr(srcArr(r, 1)))
            If col1Chk = "Sr.No" Then GoTo NextSrcRow

            ' Skip if col 2 (UHID) is blank — spacer row
            Dim uhidVal As String: uhidVal = Trim(CStr(srcArr(r, cU)))
            If uhidVal = "" Then GoTo NextSrcRow

            ' Skip total rows — col 1 starts with "Total"
            Dim col1Val As String: col1Val = Trim(CStr(srcArr(r, 1)))
            If Left(UCase(col1Val), 5) = "TOTAL" Then GoTo NextSrcRow

            ' Skip if Final Doc Share is 0/blank (summary/total markers)
            Dim fdsVal As Double
            If cJ > 0 And cJ <= lastC Then fdsVal = val(srcArr(r, cJ)) Else fdsVal = 0

            ' One entry per unique UHID+BillNo per sheet
            Dim billKey As String
            billKey = uhidVal & "|" & Trim(CStr(srcArr(r, cB)))
            If dictSeen.exists(billKey) Then GoTo NextSrcRow

            ' Skip if FinalDocShare = 0 for sheets where it matters
            ' (but allow Phys.CrossVisits and Phys.Procedures which may vary)
            If fdsVal = 0 And shNm <> SHEET_PHYS_CROSSVISITS And shNm <> SHEET_PHYS_PROC Then
                GoTo NextSrcRow
            End If

            dictSeen(billKey) = True

            ' Write to SingleSheet
            wsSS.Cells(outRow, 1).Value = srNo
            wsSS.Cells(outRow, 2).Value = uhidVal
            If cIP > 0 And cIP <= lastC Then wsSS.Cells(outRow, 3).Value = Trim(CStr(srcArr(r, cIP)))
            wsSS.Cells(outRow, 4).Value = Trim(CStr(srcArr(r, cB)))
            wsSS.Cells(outRow, 5).Value = srcArr(r, cD)
            wsSS.Cells(outRow, 5).NumberFormat = "dd-mmm-yyyy"
            wsSS.Cells(outRow, 6).Value = Trim(CStr(srcArr(r, cP)))
            wsSS.Cells(outRow, 7).Value = Trim(CStr(srcArr(r, cF)))
            If cG > 0 Then wsSS.Cells(outRow, 8).Value = Trim(CStr(srcArr(r, cG)))
            If cH > 0 Then wsSS.Cells(outRow, 9).Value = Trim(CStr(srcArr(r, cH)))
            wsSS.Cells(outRow, 10).Value = shNm     ' Type = sheet name
            If cJ > 0 And cJ <= lastC Then
                wsSS.Cells(outRow, 11).Value = val(srcArr(r, cJ))
                wsSS.Cells(outRow, 11).NumberFormat = "#,##0"
            End If
            If cK > 0 And cK <= lastC Then
                wsSS.Cells(outRow, 12).Value = val(srcArr(r, cK))
                wsSS.Cells(outRow, 12).NumberFormat = "#,##0"
            End If

            outRow = outRow + 1: srNo = srNo + 1
NextSrcRow:
        Next r

NextSheet:
        Set wsSrc = Nothing
    Next sd

    ' ---- Format SingleSheet ----
    Call ApplyStdColWidths(wsSS, 12, 11)  ' col 11 = Final Doc Share

    ' Freeze row 1
    wsSS.Activate
    wsSS.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsSS.Cells(1, 1).Select

    ' ---- Export as SingleSheet.xls ----
    Dim savePath As String
    savePath = ThisWorkbook.Path & Application.PathSeparator & "SingleSheet.xls"

    On Error Resume Next
    Application.DisplayAlerts = False
    ' Copy to new workbook and save as xls
    Dim wbExport As Workbook
    wsSS.Copy
    Set wbExport = ActiveWorkbook
    wbExport.SaveAs fileName:=savePath, FileFormat:=xlExcel8
    wbExport.Close SaveChanges:=False
    Application.DisplayAlerts = True
    On Error GoTo 0

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

    Dim msg As String
    msg = "SingleSheet created with " & (srNo - 1) & " row(s)." & vbNewLine & _
          "Also saved as: " & savePath
    MsgBox msg, vbInformation, "Single Sheet"

End Sub
