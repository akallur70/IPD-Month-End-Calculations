Attribute VB_Name = "PackageSheets"
Option Explicit

Public Function GetPackagePayoutHeaders(ByVal systemName As String) As Variant
    GetPackagePayoutHeaders = GetSheetHeaders(systemName, SHEET_PKG_SURGEONS)
End Function

Public Function GetPackagePayoutTabColor(ByVal systemName As String) As Long
    GetPackagePayoutTabColor = GetSheetTabColor(systemName, SHEET_PKG_SURGEONS)
End Function

' (Full implementation - see original for inline comments)
' =====================================================
Sub CreatePkgSurgeons()

    ' =====================================================
    ' PACKAGE PAYOUTS
    '
    ' Row 1  = Column headers (frozen)
    ' Row 2  = Section header
    ' Row 3+ = Data
    '
    ' Column layout (main sections, 28 cols):
    '   A=Sr.No  B=UHID  C=Bill No  D=Discharge Date  E=Patient Name
    '   F=Doctor Name  G=Surgery Name  H=(blank)
    '   I=Surgery Package Charges  J=Net Amount  K=LOS  L=Company Name
    '   M=(blank)  N=Asst. Doc Share  O=Anaesthetist Share
    '   P=Consultations  Q=Radiology  R=Lab  S=Pharmacy
    '   T=Procedure Charges  U=All Else
    '   V=Case Type  W=Doc Speciality  X=Discharge Bed  Y=Discharge Ward
    '   Z=Bill Type  AA=Individual Due  AB=Company Due
    '
    ' Procedures sub-section (13 cols, same as SP sub-sections):
    '   1-7 data, 8=Amount, 9=(blank), 10=Net Amount, 11=LOS,
    '   12=Company Name, 13=(blank)
    '
    ' Column widths: E(5) G(7) X(24) Y(25) = 32, all others = 12
    ' Highlight: Yellow=LOS<=1, Purple=LOS<=1+Corp, Blue=Corp only
    ' Bucket sort per doctor: plain rows first, blue (Corp+CR) last
    ' =====================================================

    Dim wsF As Worksheet, wsPP As Worksheet, wsB As Worksheet
    Dim lastRowF As Long, i As Long, k As Long





    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found. Please run All Modules first.", vbExclamation, "Pkg Surgeons"
        GoTo PPCleanup
    End If

    ' Load Breakup sheet for SurgeonFee Net lookup (Point 4)
    Dim idxBreak  As Object
    Dim bLastRow  As Long
    Dim bUHID2    As Long, bInvoice2 As Long, bSurgName2 As Long
    Dim bSurgNet2 As Long, bAnaNet2  As Long, bAsstNet2  As Long

    On Error Resume Next
    Set wsB = ThisWorkbook.Sheets("Breakup")
    On Error GoTo 0

    If Not wsB Is Nothing Then
        Set idxBreak = BuildColIndex(wsB)
        bLastRow = wsB.Cells(wsB.Rows.Count, 1).End(xlUp).Row
        bUHID2 = ColNum(idxBreak, "UHID")
        bInvoice2 = ColNum(idxBreak, "InvoiceNo")
        bSurgName2 = ColNum(idxBreak, "SurgeryName")
        bSurgNet2 = ColNum(idxBreak, "SurgeonFee Net")
        bAnaNet2 = ColNum(idxBreak, "Anesthesia Net")
        bAsstNet2 = ColNum(idxBreak, "AsstSurgeonCharges Net")
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_PKG_SURGEONS).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsPP = GetTargetWB().Sheets.Add
    wsPP.name = SHEET_PKG_SURGEONS
    wsPP.Tab.Color = GetPackagePayoutTabColor(GetCurrentHospitalSystem())

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row

    ' Read all FinalClean into array - eliminates per-cell COM calls
    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict

    Dim dictPPBills As Object
    Set dictPPBills = CreateObject("Scripting.Dictionary"): dictPPBills.CompareMode = 1
    Dim cK As Variant
    For Each cK In dictClass.Keys
        If CStr(dictClass(cK)) = BCLASS_PP Then dictPPBills(CStr(cK)) = True
    Next cK

    Dim dictPPAmts As Object
    Set dictPPAmts = CreateObject("Scripting.Dictionary"): dictPPAmts.CompareMode = 1
    Dim ppSumRowDict  As Object:   Set ppSumRowDict = BuildSumRowDict(fcData, lastRowF)
    Dim ppAllElseSvcs As Variant:  ppAllElseSvcs = GetAllElseServices()
    Dim ppBkVar As Variant
    For Each ppBkVar In dictPPBills.Keys
        Dim ppPts As Variant: ppPts = Split(CStr(ppBkVar), "|")
        dictPPAmts(CStr(ppBkVar)) = ComputeBillAmounts(fcData, ppSumRowDict, ppAllElseSvcs, CStr(ppPts(0)), CStr(ppPts(1)))
    Next ppBkVar

    ' OT amounts not needed for Package Payouts — a dummy dict absorbs that case.
    Dim ppDictSumRow   As Object: Set ppDictSumRow = CreateObject("Scripting.Dictionary"): ppDictSumRow.CompareMode = 1
    Dim ppDictConsultT As Object: Set ppDictConsultT = CreateObject("Scripting.Dictionary"): ppDictConsultT.CompareMode = 1
    Dim ppDictAsstAmt  As Object: Set ppDictAsstAmt = CreateObject("Scripting.Dictionary"): ppDictAsstAmt.CompareMode = 1
    Dim ppDictAnaAmt   As Object: Set ppDictAnaAmt = CreateObject("Scripting.Dictionary"): ppDictAnaAmt.CompareMode = 1
    Dim ppDictOTDummy  As Object: Set ppDictOTDummy = CreateObject("Scripting.Dictionary"): ppDictOTDummy.CompareMode = 1
    Call BuildBillDetailDicts(fcData, lastRowF, ppDictSumRow, ppDictAsstAmt, ppDictAnaAmt, ppDictOTDummy, ppDictConsultT)

    ' Shared column header array for main sections
    Dim ppColHdr As Variant
    ppColHdr = GetPackagePayoutHeaders(GetCurrentHospitalSystem())

    ' =============================================
    ' SECTION 1: PACKAGE PAYOUTS (Surgery Package)
    ' Row 1 = col headers (frozen), Row 2 = section banner
    ' =============================================
    Dim ppWriteRow As Long: ppWriteRow = 1

    Call WriteColHeaders(wsPP, ppWriteRow, ppColHdr)

    ' Freeze row 1
    wsPP.Activate
    wsPP.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsPP.Cells(ppWriteRow, 1).Select

    Dim dictPPDocs As Object
    Set dictPPDocs = CreateObject("Scripting.Dictionary"): dictPPDocs.CompareMode = 1
    Dim dictPPFirstPkg As Object
    Set dictPPFirstPkg = CreateObject("Scripting.Dictionary"): dictPPFirstPkg.CompareMode = 1

    ' Pass 1: Surgery Package rows
    ' Each Surgery Package row for a UHID+BillNo gets its own entry.
    ' rd(7) = that row's individual Col K (Surgery Package Amt for that row).
    ' rd(6) = Net Amount from orange summary row (on every row).
    ' Analytics fields (Consult, Radio, Lab etc.) only on first row per bill.
    For i = 2 To lastRowF
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) = SVC_SURGERY_PACKAGE Then
            Dim ppU1 As String: ppU1 = Trim(CStr(fcData(i, FC_UHID)))
            Dim ppB1 As String: ppB1 = Trim(CStr(fcData(i, FC_BILLNO)))
            If Not BillPassesFilter(ppB1) Then GoTo NextPPPkg
            Dim ppBk1 As String: ppBk1 = ppU1 & "|" & ppB1
            If Not dictPPAmts.exists(ppBk1) Then GoTo NextPPPkg
            If val(fcData(i, FC_NETAMT)) = 0 Then GoTo NextPPPkg

            Dim ppDoc1  As String: ppDoc1 = Trim(CStr(fcData(i, FC_PERFDOC)))
            Dim ppItem1 As String: ppItem1 = Trim(CStr(fcData(i, FC_ITEMNAME)))
            Dim ppIsFirst1 As Boolean: ppIsFirst1 = Not dictPPFirstPkg.exists(ppBk1)
            If ppIsFirst1 Then dictPPFirstPkg(ppBk1) = True

            Dim ppBA1 As Variant: ppBA1 = dictPPAmts(ppBk1)
            Dim ppSR1 As Long: ppSR1 = IIf(ppDictSumRow.exists(ppBk1), CLng(ppDictSumRow(ppBk1)), 0)

            Dim ppThisRowAmt As Double: ppThisRowAmt = val(fcData(i, FC_NETAMT))
            Dim ppSummaryNet As Double: ppSummaryNet = 0
            If ppSR1 > 0 Then ppSummaryNet = val(fcData(ppSR1, FC_NETAMT))

            Dim ppConsult1 As Double: ppConsult1 = 0
            If ppIsFirst1 Then
                If ppDictConsultT.exists(ppBk1) Then ppConsult1 = val(ppDictConsultT(ppBk1))
            End If

            Dim rdPP1(29) As Variant
            rdPP1(0) = ppU1: rdPP1(1) = ppB1
            rdPP1(29) = fcData(i, FC_IPNO)   'IPNo
            rdPP1(2) = fcData(i, FC_DISCHARGE)
            rdPP1(3) = fcData(i, FC_PATNAME)
            rdPP1(4) = ppDoc1: rdPP1(5) = ppItem1
            rdPP1(6) = ppSummaryNet
            rdPP1(7) = ppThisRowAmt
            rdPP1(26) = Trim(CStr(fcData(i, FC_ADMDOC)))

            ' Breakup lookup still uses wsB.Cells (Breakup sheet not read into array)
            Dim pp1SurgNet As Double: pp1SurgNet = 0
            Dim pp1AnaNet  As Double: pp1AnaNet = 0
            Dim pp1AsstNet As Double: pp1AsstNet = 0
            If Not wsB Is Nothing And bLastRow > 1 Then
                Dim pp1Br As Long
                For pp1Br = 2 To bLastRow
                    If Trim(CStr(wsB.Cells(pp1Br, bUHID2).Value)) = ppU1 And _
                       Trim(CStr(wsB.Cells(pp1Br, bInvoice2).Value)) = ppB1 And _
                       Trim(CStr(wsB.Cells(pp1Br, bSurgName2).Value)) = ppItem1 Then
                        pp1SurgNet = val(wsB.Cells(pp1Br, bSurgNet2).Value)
                        pp1AnaNet = val(wsB.Cells(pp1Br, bAnaNet2).Value)
                        pp1AsstNet = val(wsB.Cells(pp1Br, bAsstNet2).Value)
                        Exit For
                    End If
                Next pp1Br
            End If

            rdPP1(8) = pp1SurgNet: rdPP1(9) = pp1AsstNet: rdPP1(10) = pp1AnaNet
            rdPP1(11) = IIf(ppIsFirst1, ppConsult1, 0)
            rdPP1(12) = IIf(ppIsFirst1, ppBA1(4), 0)
            rdPP1(13) = IIf(ppIsFirst1, ppBA1(5), 0)
            rdPP1(14) = IIf(ppIsFirst1, ppBA1(6), 0)
            rdPP1(15) = IIf(ppIsFirst1, ppBA1(2), 0)
            rdPP1(16) = IIf(ppIsFirst1, ppBA1(3), 0)
            If ppSR1 > 0 Then
                rdPP1(17) = fcData(ppSR1, 24): rdPP1(18) = fcData(ppSR1, 25)
                rdPP1(19) = fcData(ppSR1, FC_DISCHBED): rdPP1(20) = fcData(ppSR1, FC_DISCHWARD)
                rdPP1(21) = val(fcData(ppSR1, FC_LOS))
                rdPP1(22) = fcData(ppSR1, FC_BILLTYPE)
                rdPP1(23) = fcData(ppSR1, 36): rdPP1(24) = fcData(ppSR1, 37)
                rdPP1(25) = fcData(ppSR1, FC_COMP)
                rdPP1(27) = fcData(ppSR1, FC_BEDTYPE)
                rdPP1(28) = fcData(ppSR1, FC_SURGERYLEVEL)
            Else
                Dim pi1 As Long: For pi1 = 17 To 25: rdPP1(pi1) = "": Next pi1
                rdPP1(27) = "": rdPP1(28) = ""
            End If

            If Not dictPPDocs.exists(ppDoc1) Then
                Dim newPPC1 As Collection: Set newPPC1 = New Collection
                dictPPDocs.Add ppDoc1, newPPC1
            End If
            dictPPDocs(ppDoc1).Add rdPP1
        End If
NextPPPkg:
    Next i

    ' Pass 2: SurgeonFee Net rows for PP bills
    ' Handles combination bills that have both Surgery Package and SurgeonFee Net entries.
    ' H = SurgeonFee Net amount from FinalClean (the row itself).
    ' O = Asst. Surgeon Charges Net from FinalClean (same UHID+BillNo+ItemName).
    ' P = Anesthesia Net from FinalClean (same UHID+BillNo+ItemName).
    ' No Breakup lookup — values come directly from FinalClean.
    ' Net Amount (K) comes from the FinalClean orange summary row.
    For i = 2 To lastRowF
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) = SVC_SURGEONFEE Then
            Dim ppU2 As String: ppU2 = Trim(CStr(fcData(i, FC_UHID)))
            Dim ppB2 As String: ppB2 = Trim(CStr(fcData(i, FC_BILLNO)))
            Dim ppBk2 As String: ppBk2 = ppU2 & "|" & ppB2
            If Not dictPPAmts.exists(ppBk2) Then GoTo NextPPSF

            Dim ppDoc2  As String: ppDoc2 = Trim(CStr(fcData(i, FC_PERFDOC)))
            Dim ppItem2 As String: ppItem2 = Trim(CStr(fcData(i, FC_ITEMNAME)))
            Dim ppSurgA As Double: ppSurgA = val(fcData(i, FC_NETAMT))

            ' O(1) dict lookups replace inner For k loop
            Dim ppAsstKey As String: ppAsstKey = ppBk2 & "|" & ppItem2
            Dim ppAsstA As Double: ppAsstA = IIf(ppDictAsstAmt.exists(ppAsstKey), val(ppDictAsstAmt(ppAsstKey)), 0)
            Dim ppAnaA  As Double: ppAnaA = IIf(ppDictAnaAmt.exists(ppAsstKey), val(ppDictAnaAmt(ppAsstKey)), 0)

            Dim ppSR2     As Long:   ppSR2 = IIf(ppDictSumRow.exists(ppBk2), CLng(ppDictSumRow(ppBk2)), 0)
            Dim ppNetAmt2 As Double: ppNetAmt2 = 0
            If ppSR2 > 0 Then ppNetAmt2 = val(fcData(ppSR2, FC_NETAMT))

            Dim rdPP2(29) As Variant
            rdPP2(0) = ppU2: rdPP2(1) = ppB2
            rdPP2(29) = fcData(i, FC_IPNO)   'IPNo
            rdPP2(2) = fcData(i, FC_DISCHARGE)
            rdPP2(3) = fcData(i, FC_PATNAME)
            rdPP2(4) = ppDoc2: rdPP2(5) = ppItem2
            rdPP2(6) = ppNetAmt2: rdPP2(7) = 0
            rdPP2(8) = ppSurgA: rdPP2(9) = ppAsstA: rdPP2(10) = ppAnaA
            Dim pi2 As Long: For pi2 = 11 To 16: rdPP2(pi2) = 0: Next pi2
            rdPP2(26) = Trim(CStr(fcData(i, FC_ADMDOC)))
            If ppSR2 > 0 Then
                rdPP2(17) = fcData(ppSR2, 24): rdPP2(18) = fcData(ppSR2, 25)
                rdPP2(19) = fcData(ppSR2, FC_DISCHBED): rdPP2(20) = fcData(ppSR2, FC_DISCHWARD)
                rdPP2(21) = val(fcData(ppSR2, FC_LOS))
                rdPP2(22) = fcData(ppSR2, FC_BILLTYPE)
                rdPP2(23) = fcData(ppSR2, 36): rdPP2(24) = fcData(ppSR2, 37)
                rdPP2(25) = fcData(ppSR2, FC_COMP)
                rdPP2(27) = fcData(ppSR2, FC_BEDTYPE)
                rdPP2(28) = fcData(ppSR2, FC_SURGERYLEVEL)
            Else
                For pi2 = 17 To 25: rdPP2(pi2) = "": Next pi2
                rdPP2(27) = "": rdPP2(28) = ""
            End If

            If Not dictPPDocs.exists(ppDoc2) Then
                Dim newPPC2 As Collection: Set newPPC2 = New Collection
                dictPPDocs.Add ppDoc2, newPPC2
            End If
            dictPPDocs(ppDoc2).Add rdPP2
        End If
NextPPSF:
    Next i

    If dictPPDocs.Count = 0 Then
        Application.DisplayAlerts = False
        wsPP.Delete
        Application.DisplayAlerts = True
        GoTo PPCleanup
    End If

    Call WritePP27Rows(wsPP, ppWriteRow, dictPPDocs)
    Call ApplyBorders(wsPP, 3, ppWriteRow - 1, PP_COLS)
    Call ApplyThickOutsideBorder(wsPP, 1, ppWriteRow - 1, 10, 11)

    Call ApplyStdColWidths(wsPP, PP_COLS, 10)
    wsPP.Cells(1, 1).Select: wsPP.Activate

PPCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub
' =====================================================
' PKG MTP — Hospital Package & MTP (separate sheet)
' =====================================================
Sub CreatePkgMTP()
    Dim wsF As Worksheet, wsPP As Worksheet, lastRowF As Long, i As Long
    Application.ScreenUpdating = False: Application.EnableEvents = False: Application.Calculation = xlCalculationManual
    On Error Resume Next: Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN): On Error GoTo 0
    If wsF Is Nothing Then MsgBox "FinalClean not found.", vbExclamation, "Pkg MTP": GoTo MTPCleanup
    On Error Resume Next: Application.DisplayAlerts = False: ThisWorkbook.Sheets(SHEET_PKG_MTP).Delete: Application.DisplayAlerts = True: On Error GoTo 0
    Set wsPP = GetTargetWB().Sheets.Add: wsPP.name = SHEET_PKG_MTP
    wsPP.Tab.Color = GetCurrentTabColor(SHEET_PKG_MTP)
    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row
    Dim fcData As Variant: fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value
    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict
    Dim dictHMPNZ As Object: Set dictHMPNZ = CreateObject("Scripting.Dictionary"): dictHMPNZ.CompareMode = 1
    Dim cK As Variant
    For Each cK In dictClass.Keys
        If CStr(dictClass(cK)) = BCLASS_HMP Then
            Dim hmpBkCk As String: hmpBkCk = CStr(cK)
            Dim hv As Long
            For hv = 2 To lastRowF
                Dim hvU As String: hvU = Trim(CStr(fcData(hv, FC_UHID))): Dim hvB As String: hvB = Trim(CStr(fcData(hv, FC_BILLNO)))
                If hvU & "|" & hvB = hmpBkCk Then
                    Dim hvItem As String: hvItem = Trim(UCase(CStr(fcData(hv, FC_ITEMNAME))))
                    If (hvItem = ITEM_MTP Or hvItem = ITEM_HOSPITAL_PKG) And val(fcData(hv, FC_NETAMT)) <> 0 Then
                        If Not dictHMPNZ.exists(hmpBkCk) Then dictHMPNZ(hmpBkCk) = True
                    End If
                End If
            Next hv
        End If
    Next cK
    Dim dictHMPAmts As Object: Set dictHMPAmts = CreateObject("Scripting.Dictionary"): dictHMPAmts.CompareMode = 1
    Dim hmpSumRowDict As Object: Set hmpSumRowDict = BuildSumRowDict(fcData, lastRowF)
    Dim hmpAllElseSvcs As Variant: hmpAllElseSvcs = GetAllElseServices()
    Dim hmpBkVar As Variant: For Each hmpBkVar In dictHMPNZ.Keys: Dim hmpPts As Variant: hmpPts = Split(CStr(hmpBkVar), "|"): dictHMPAmts(CStr(hmpBkVar)) = ComputeBillAmounts(fcData, hmpSumRowDict, hmpAllElseSvcs, CStr(hmpPts(0)), CStr(hmpPts(1))): Next hmpBkVar
    Dim ppDictSumRow As Object: Set ppDictSumRow = CreateObject("Scripting.Dictionary"): ppDictSumRow.CompareMode = 1
    Dim ppDictConsultT As Object: Set ppDictConsultT = CreateObject("Scripting.Dictionary"): ppDictConsultT.CompareMode = 1
    Dim ppPsi As Long
    For ppPsi = 2 To lastRowF
        Dim ppPsBk As String: ppPsBk = Trim(CStr(fcData(ppPsi, FC_UHID))) & "|" & Trim(CStr(fcData(ppPsi, FC_BILLNO)))
        If ppPsBk = "|" Then GoTo NextMTPPreScan
        If Trim(CStr(fcData(ppPsi, FC_SVCNAME))) = "" And Trim(CStr(fcData(ppPsi, FC_UHID))) <> "" Then
            If Not ppDictSumRow.exists(ppPsBk) Then ppDictSumRow(ppPsBk) = ppPsi
            GoTo NextMTPPreScan
        End If
        If Trim(UCase(CStr(fcData(ppPsi, FC_SVCNAME)))) = SVC_CONSULTATIONS Then ppDictConsultT(ppPsBk) = val(IIf(ppDictConsultT.exists(ppPsBk), ppDictConsultT(ppPsBk), 0)) + val(fcData(ppPsi, FC_NETAMT))
NextMTPPreScan:
    Next ppPsi
    Dim ppWriteRow As Long: ppWriteRow = 1
    Call WriteColHeaders(wsPP, ppWriteRow, GetCurrentHeaders(SHEET_PKG_MTP))
    wsPP.Activate: wsPP.Rows(2).Select: ActiveWindow.FreezePanes = True: wsPP.Cells(1, 1).Select
    Dim dictHMPDocs As Object: Set dictHMPDocs = CreateObject("Scripting.Dictionary"): dictHMPDocs.CompareMode = 1
    Dim dictHMPFirst As Object: Set dictHMPFirst = CreateObject("Scripting.Dictionary"): dictHMPFirst.CompareMode = 1
    For i = 2 To lastRowF
        Dim hmpU2 As String: hmpU2 = Trim(CStr(fcData(i, FC_UHID))): If hmpU2 = "" Then GoTo NextHMPRow2
        Dim hmpB2 As String: hmpB2 = Trim(CStr(fcData(i, FC_BILLNO)))
        If Not BillPassesFilter(hmpB2) Then GoTo NextHMPRow2
        Dim hmpBk2 As String: hmpBk2 = hmpU2 & "|" & hmpB2
        If Not dictHMPAmts.exists(hmpBk2) Then GoTo NextHMPRow2
        Dim hmpItem2 As String: hmpItem2 = Trim(UCase(CStr(fcData(i, FC_ITEMNAME))))
        Dim hmpAmt2 As Double: hmpAmt2 = val(fcData(i, FC_NETAMT))
        If hmpItem2 <> ITEM_MTP And hmpItem2 <> ITEM_HOSPITAL_PKG Then GoTo NextHMPRow2
        If hmpAmt2 = 0 Then GoTo NextHMPRow2
        Dim hmpDocName As String
        If hmpItem2 = ITEM_MTP Then
            hmpDocName = Trim(CStr(fcData(i, FC_ADMDOC)))
        ElseIf UCase(Trim(CStr(fcData(i, FC_PERFDOC)))) = "INHOUSE" Then
            hmpDocName = Trim(CStr(fcData(i, FC_ADMDOC)))
        Else
            hmpDocName = Trim(CStr(fcData(i, FC_PERFDOC)))
        End If
        Dim hmpItemNm As String: hmpItemNm = Trim(CStr(fcData(i, FC_ITEMNAME)))
        Dim hmpIsFirst As Boolean: hmpIsFirst = Not dictHMPFirst.exists(hmpBk2): If hmpIsFirst Then dictHMPFirst(hmpBk2) = True
        Dim hmpBA As Variant: hmpBA = dictHMPAmts(hmpBk2)
        Dim hmpSR As Long: hmpSR = IIf(ppDictSumRow.exists(hmpBk2), CLng(ppDictSumRow(hmpBk2)), 0)
        Dim hmpConsult As Double: hmpConsult = 0: If hmpIsFirst And ppDictConsultT.exists(hmpBk2) Then hmpConsult = val(ppDictConsultT(hmpBk2))
        Dim rdHMP(29) As Variant
        rdHMP(0) = hmpU2: rdHMP(1) = hmpB2: rdHMP(29) = fcData(i, FC_IPNO)   'IPNo
        rdHMP(2) = fcData(i, FC_DISCHARGE): rdHMP(3) = fcData(i, FC_PATNAME)
        rdHMP(4) = hmpDocName: rdHMP(5) = hmpItemNm
        If hmpIsFirst And hmpSR > 0 Then rdHMP(6) = val(fcData(hmpSR, FC_NETAMT)) Else rdHMP(6) = 0
        rdHMP(7) = 0: rdHMP(8) = 0: rdHMP(9) = 0: rdHMP(10) = 0
        rdHMP(11) = IIf(hmpIsFirst, hmpConsult, 0): rdHMP(12) = IIf(hmpIsFirst, hmpBA(4), 0): rdHMP(13) = IIf(hmpIsFirst, hmpBA(5), 0)
        rdHMP(14) = IIf(hmpIsFirst, hmpBA(6), 0): rdHMP(15) = IIf(hmpIsFirst, hmpBA(2), 0): rdHMP(16) = IIf(hmpIsFirst, hmpBA(3), 0)
        rdHMP(26) = Trim(CStr(fcData(i, FC_ADMDOC)))
        If hmpIsFirst And hmpSR > 0 Then
            rdHMP(17) = fcData(hmpSR, 24): rdHMP(18) = fcData(hmpSR, 25)
            rdHMP(19) = fcData(hmpSR, FC_DISCHBED): rdHMP(20) = fcData(hmpSR, FC_DISCHWARD)
            rdHMP(21) = val(fcData(hmpSR, FC_LOS)): rdHMP(22) = fcData(hmpSR, FC_BILLTYPE)
            rdHMP(23) = fcData(hmpSR, 36): rdHMP(24) = fcData(hmpSR, 37): rdHMP(25) = fcData(hmpSR, FC_COMP)
            rdHMP(27) = fcData(hmpSR, FC_BEDTYPE): rdHMP(28) = fcData(hmpSR, FC_SURGERYLEVEL)
        Else
            Dim hi2 As Long: For hi2 = 17 To 25: rdHMP(hi2) = "": Next hi2
            rdHMP(27) = "": rdHMP(28) = ""
        End If
        If Not dictHMPDocs.exists(hmpDocName) Then
            Dim newHMPC2 As Collection
            Set newHMPC2 = New Collection
            dictHMPDocs.Add hmpDocName, newHMPC2
        End If
        dictHMPDocs(hmpDocName).Add rdHMP
NextHMPRow2:
    Next i
    If dictHMPDocs.Count = 0 Then
        Application.DisplayAlerts = False
        wsPP.Delete
        Application.DisplayAlerts = True
        GoTo MTPCleanup
    End If

    Call WritePP27Rows(wsPP, ppWriteRow, dictHMPDocs)
    Call ApplyBorders(wsPP, 3, ppWriteRow - 1, PP_COLS)
    Call ApplyThickOutsideBorder(wsPP, 1, ppWriteRow - 1, 10, 11)
    Call ApplyStdColWidths(wsPP, PP_COLS, 10)
    wsPP.Cells(1, 1).Select: wsPP.Activate
MTPCleanup:
    Application.Calculation = xlCalculationAutomatic: Application.ScreenUpdating = True: Application.EnableEvents = True
End Sub
' =====================================================
' PKG PROCEDURES — separate sheet
' Layout (16 cols): A-G same as main, H=Procedure,
' I=System Doc Share, J=Final Doc Share, K=Net Amount,
' L=BedType, M=Surgery Level, N=LOS, O=Company, P=blank
' =====================================================
Sub CreatePkgProcedures()
    Dim wsF As Worksheet, wsPP As Worksheet, lastRowF As Long, i As Long
    Application.ScreenUpdating = False: Application.EnableEvents = False: Application.Calculation = xlCalculationManual
    On Error Resume Next: Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN): On Error GoTo 0
    If wsF Is Nothing Then MsgBox "FinalClean not found.", vbExclamation, "Pkg Procedures": GoTo PkgProcCleanup
    On Error Resume Next: Application.DisplayAlerts = False: ThisWorkbook.Sheets(SHEET_PKG_PROC).Delete: Application.DisplayAlerts = True: On Error GoTo 0
    Set wsPP = GetTargetWB().Sheets.Add: wsPP.name = SHEET_PKG_PROC
    wsPP.Tab.Color = GetCurrentTabColor(SHEET_PKG_PROC)
    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row
    Dim fcData As Variant: fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value
    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict
    Dim ppDictSumRow As Object: Set ppDictSumRow = CreateObject("Scripting.Dictionary"): ppDictSumRow.CompareMode = 1
    Dim ppPsi As Long
    For ppPsi = 2 To lastRowF
        Dim ppPsBk As String: ppPsBk = Trim(CStr(fcData(ppPsi, FC_UHID))) & "|" & Trim(CStr(fcData(ppPsi, FC_BILLNO)))
        If ppPsBk <> "|" And Trim(CStr(fcData(ppPsi, FC_SVCNAME))) = "" And Trim(CStr(fcData(ppPsi, FC_UHID))) <> "" Then
            If Not ppDictSumRow.exists(ppPsBk) Then ppDictSumRow(ppPsBk) = ppPsi
        End If
    Next ppPsi
    Dim ppWriteRow As Long: ppWriteRow = 1
    Call WriteColHeaders(wsPP, ppWriteRow, GetCurrentHeaders(SHEET_PKG_PROC))
    wsPP.Activate: wsPP.Rows(2).Select: ActiveWindow.FreezePanes = True: wsPP.Cells(1, 1).Select
    Dim dictProcDocs As Object: Set dictProcDocs = CreateObject("Scripting.Dictionary"): dictProcDocs.CompareMode = 1
    For i = 2 To lastRowF
        Dim prU As String: prU = Trim(CStr(fcData(i, FC_UHID))): If prU = "" Then GoTo NextPkgProcRow
        Dim prB As String: prB = Trim(CStr(fcData(i, FC_BILLNO)))
        If Not BillPassesFilter(prB) Then GoTo NextPkgProcRow
        Dim prBk As String: prBk = prU & "|" & prB
        Dim prClass As String: prClass = CStr(dictClass(prBk))
        If prClass <> BCLASS_PP And prClass <> BCLASS_HMP Then GoTo NextPkgProcRow
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) <> SVC_PROCEDURE_CHARGES Then GoTo NextPkgProcRow
        Dim prDoc As String: prDoc = Trim(CStr(fcData(i, FC_PERFDOC)))
        If UCase(prDoc) = "INHOUSE" Or UCase(prDoc) = "SVH DOCTOR" Or UCase(prDoc) = "CASUALTY DOCTOR" Or UCase(prDoc) = "RMO" Then GoTo NextPkgProcRow
        If Trim(UCase(CStr(fcData(i, FC_ITEMNAME)))) = ITEM_HOSPITAL_PKG Then GoTo NextPkgProcRow
        Dim prAmt As Double: prAmt = val(fcData(i, FC_NETAMT)): If prAmt = 0 Then GoTo NextPkgProcRow
        Dim prSumRow As Long: prSumRow = IIf(ppDictSumRow.exists(prBk), CLng(ppDictSumRow(prBk)), 0)
        Dim prNetAmt As Double: prNetAmt = 0: Dim prLOS As Variant: prLOS = "": Dim prComp As String: prComp = "": Dim prSurgLvl As String: prSurgLvl = ""
        If prSumRow > 0 Then
            prNetAmt = val(fcData(prSumRow, FC_NETAMT))
            prLOS = val(fcData(prSumRow, FC_LOS))
            prComp = FirstWord(CStr(fcData(prSumRow, FC_COMP)))
            prSurgLvl = CStr(fcData(prSumRow, FC_SURGERYLEVEL))
        End If
        Dim prRow(13) As Variant
        prRow(0) = prU: prRow(1) = prB: prRow(13) = fcData(i, FC_IPNO)   'IPNo
        prRow(2) = fcData(i, FC_DISCHARGE): prRow(3) = fcData(i, FC_PATNAME)
        prRow(4) = prDoc: prRow(5) = Trim(CStr(fcData(i, FC_ADMDOC))): prRow(6) = Trim(CStr(fcData(i, FC_ITEMNAME)))
        prRow(7) = prAmt: prRow(8) = prNetAmt: prRow(9) = prLOS: prRow(10) = prComp
        If prSumRow > 0 Then prRow(11) = fcData(prSumRow, FC_BEDTYPE) Else prRow(11) = ""
        prRow(12) = prSurgLvl
        If Not dictProcDocs.exists(prDoc) Then
            Dim newPkgProcCol As Collection
            Set newPkgProcCol = New Collection
            dictProcDocs.Add prDoc, newPkgProcCol
        End If
        dictProcDocs(prDoc).Add prRow
NextPkgProcRow:
    Next i
    Dim procDocKey As Variant, procDCol As Collection, procRd As Variant, procSrNo As Long
    procSrNo = 1
    For Each procDocKey In dictProcDocs.Keys
        Set procDCol = dictProcDocs(procDocKey): Dim procTS As Long: procTS = ppWriteRow
        Dim prcBkt(1) As Collection: Dim prcB As Long: For prcB = 0 To 1: Set prcBkt(prcB) = New Collection: Next prcB
        For Each procRd In procDCol: prcBkt(GetHighlightBucket(CStr(procRd(1)), CStr(procRd(10)))).Add procRd: Next procRd
        For prcB = 0 To 1
            For Each procRd In prcBkt(prcB)
                wsPP.Cells(ppWriteRow, 1).Value = procSrNo
                wsPP.Cells(ppWriteRow, 2).Value = procRd(0): wsPP.Cells(ppWriteRow, 3).Value = procRd(13): wsPP.Cells(ppWriteRow, 4).Value = procRd(1): wsPP.Cells(ppWriteRow, 5).Value = procRd(2): wsPP.Cells(ppWriteRow, 6).Value = procRd(3)
                wsPP.Cells(ppWriteRow, 7).Value = procRd(4): wsPP.Cells(ppWriteRow, 8).Value = procRd(5): wsPP.Cells(ppWriteRow, 9).Value = procRd(6)
                wsPP.Cells(ppWriteRow, 10).Value = Round(val(procRd(7)), 0)
                wsPP.Cells(ppWriteRow, 11).Value = Round(val(procRd(7)), 0): wsPP.Cells(ppWriteRow, 11).Font.Italic = True
                wsPP.Cells(ppWriteRow, 12).Value = Round(val(procRd(8)), 0): wsPP.Cells(ppWriteRow, 13).Value = procRd(11): wsPP.Cells(ppWriteRow, 14).Value = procRd(12): wsPP.Cells(ppWriteRow, 15).Value = procRd(9): wsPP.Cells(ppWriteRow, 16).Value = procRd(10)
                wsPP.Cells(ppWriteRow, 5).NumberFormat = "dd-mmm-yyyy": wsPP.Cells(ppWriteRow, 10).NumberFormat = "#,##0": wsPP.Cells(ppWriteRow, 11).NumberFormat = "#,##0": wsPP.Cells(ppWriteRow, 12).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsPP, ppWriteRow, CStr(procRd(1)), CStr(procRd(10)), 16, procRd(9))
                If IsNumeric(procRd(9)) Then If CDbl(procRd(9)) <= 1 Then wsPP.Cells(ppWriteRow, 15).Font.Bold = True
                wsPP.Cells(ppWriteRow, 11).Interior.ColorIndex = xlColorIndexNone: wsPP.Cells(ppWriteRow, 17).Interior.ColorIndex = xlColorIndexNone
                ppWriteRow = ppWriteRow + 1: procSrNo = procSrNo + 1
            Next procRd
        Next prcB
    Next procDocKey
    If ppWriteRow <= 2 Then
        Application.DisplayAlerts = False
        wsPP.Delete
        Application.DisplayAlerts = True
        GoTo PkgProcCleanup
    End If

    Call ApplyBorders(wsPP, 3, ppWriteRow - 1, 17)
    Call ApplyThickOutsideBorder(wsPP, 1, ppWriteRow - 1, 10, 11)
    Call ApplyStdColWidths(wsPP, 17, 10)
    wsPP.Cells(1, 1).Select: wsPP.Activate
PkgProcCleanup:
    Application.Calculation = xlCalculationAutomatic: Application.ScreenUpdating = True: Application.EnableEvents = True
End Sub
