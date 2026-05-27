Attribute VB_Name = "PhysicianSheets"
Option Explicit

Public Function GetPhysicianPayoutHeaders(ByVal systemName As String) As Variant
    GetPhysicianPayoutHeaders = GetSheetHeaders(systemName, SHEET_PHYS_PRIMARY)
End Function

Public Function GetPhysicianPayoutTabColor(ByVal systemName As String) As Long
    GetPhysicianPayoutTabColor = GetSheetTabColor(systemName, SHEET_PHYS_PRIMARY)
End Function

' =====================================================
' PHYSICIAN PAYOUTS
'    '
' Row 1  = Column headers (frozen)
' Row 2  = Section header "Physician Payouts"
' Row 3+ = Data
'    '
' Main section (17 cols):
'   A=Sr.No  B=UHID  C=Bill No  D=Discharge  E=Patient Name
'   F=Physician Name  G=Primary Consults  H=On Call Ped.
'   I=Cross Visits  J=Radiology  K=Laboratory  L=Pharmacy
'   M=Net Amount  N=(blank)  O=(blank)  P=LOS  Q=Company Name
'    '
' Cross Visits sub-section (12 cols):
'   1-5=identifiers  6=Consultant  7=Cross Visit Amt  8=Consultant Payout
'   9=(blank)  10=(blank)  11=LOS  12=Company Name
'    '
' Procedures sub-section (12 cols):
'   1-5=identifiers  6=Doctor  7=Procedure  8=Procedure Charges
'   9=(blank)  10=(blank)  11=LOS  12=Company Name
'    '
' Net Share Amount and Physician Share columns removed.
' Column widths: E(5) = AutoFit; all others = 15 chars
' Highlight: Yellow=LOS<=1, Purple=LOS<=1+Corp, Blue=Corp only
' Bucket sort per doctor: plain rows first, blue (Corp+CR) last
' Cols N(14) and O(15) in main; cols 9 and 10 in sub-sections always colourless
' =====================================================
Sub CreatePhysPrimary()
    Dim wsF As Worksheet, wsP As Worksheet
    Dim lastRowF As Long, i As Long, m As Long





    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found. Please run All Modules first.", vbExclamation, "Phys.Primary"
        GoTo PhysCleanup
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_PHYS_PRIMARY).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsP = GetTargetWB().Sheets.Add
    wsP.name = SHEET_PHYS_PRIMARY
    wsP.Tab.Color = GetPhysicianPayoutTabColor(GetCurrentHospitalSystem())
    Dim isBorseP As Boolean: isBorseP = (UCase(GetCurrentHospitalSystem()) = UCase(SYS_BORSE))
    Dim dictVitaProc As Object: Set dictVitaProc = CreateObject("Scripting.Dictionary"): dictVitaProc.CompareMode = 1
    Dim dictDocSpec  As Object: Set dictDocSpec  = CreateObject("Scripting.Dictionary"): dictDocSpec.CompareMode = 1

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row

    ' Read FinalClean into array once - eliminates per-cell COM calls
    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    ' Build exclusion set (SP, PP, HMP, ED, IVF)
    Dim dictExclude As Object
    Set dictExclude = CreateObject("Scripting.Dictionary"): dictExclude.CompareMode = 1

    Call EnsureClassification(wsF, lastRowF)
    Dim phDictClass As Object: Set phDictClass = gClassDict

    Dim phCk As Variant
    For Each phCk In phDictClass.Keys
        Dim phClass As String: phClass = CStr(phDictClass(phCk))
        If phClass = BCLASS_SP Or phClass = BCLASS_PP Or phClass = BCLASS_HMP Or phClass = BCLASS_ED Or phClass = BCLASS_IVF Then
            dictExclude(CStr(phCk)) = True
        End If
    Next phCk

    Dim dictPhysBills As Object
    Set dictPhysBills = CreateObject("Scripting.Dictionary"): dictPhysBills.CompareMode = 1

    For i = 2 To lastRowF
        Dim phU As String: phU = Trim(CStr(fcData(i, FC_UHID)))
        Dim phB As String: phB = Trim(CStr(fcData(i, FC_BILLNO)))
        If phU = "" Then GoTo NextPhysBill
        If Not BillPassesFilter(phB) Then GoTo NextPhysBill
        Dim phKey As String: phKey = phU & "|" & phB
        If Not dictExclude.exists(phKey) And Not dictPhysBills.exists(phKey) Then
            dictPhysBills(phKey) = True
        End If
NextPhysBill:
    Next i

    ' Calculate amounts per bill
    Dim dictCalc As Object
    Set dictCalc = CreateObject("Scripting.Dictionary"): dictCalc.CompareMode = 1

    ' Pre-scan: single O(n) pass builds per-bill aggregate dicts
    ' Eliminates the inner For m loop (was O(n) per bill = O(n²) total)
    Dim phBillData As Object: Set phBillData = CreateObject("Scripting.Dictionary"): phBillData.CompareMode = 1

    Dim phPsi As Long
    For phPsi = 2 To lastRowF
        Dim phPsBk As String
        phPsBk = Trim(CStr(fcData(phPsi, FC_UHID))) & "|" & Trim(CStr(fcData(phPsi, FC_BILLNO)))
        If phPsBk = "|" Then GoTo NextPhPreScan
        If dictExclude.exists(phPsBk) Then GoTo NextPhPreScan

        Dim phPsSvc  As String: phPsSvc = Trim(UCase(CStr(fcData(phPsi, FC_SVCNAME))))
        Dim phPsItem As String: phPsItem = Trim(CStr(fcData(phPsi, FC_ITEMNAME)))
        Dim phPsAmt  As Double: phPsAmt = val(fcData(phPsi, FC_NETAMT))
        Dim phPsDoc  As String: phPsDoc = Trim(CStr(fcData(phPsi, FC_PERFDOC)))

        If Not phBillData.exists(phPsBk) Then
            ' bd: 0=admDoc 1=discharge 2=patName 3=primConsult 4=onCallPed
            '     5=crossVisits 6=radiology 7=laboratory 8=pharmacy
            '     9=procedures 10=netAmtTotal 11=LOS 12=comp 13=bedType
            '     14=IPNo 15=adminCharges
            Dim bd(15) As Variant
            Dim bdi As Long: For bdi = 0 To 15: bd(bdi) = 0: Next bdi
            bd(0) = "": bd(1) = "": bd(2) = "": bd(12) = "": bd(13) = "": bd(14) = ""
            phBillData(phPsBk) = bd
        End If

        Dim phBd As Variant: phBd = phBillData(phPsBk)

        ' Orange summary row
        If Trim(CStr(fcData(phPsi, FC_SVCNAME))) = "" And Trim(CStr(fcData(phPsi, FC_UHID))) <> "" Then
            phBd(10) = val(fcData(phPsi, FC_NETAMT))
            phBd(11) = val(fcData(phPsi, FC_LOS))
            phBd(12) = FirstWord(CStr(fcData(phPsi, FC_COMP)))
            phBd(13) = fcData(phPsi, FC_BEDTYPE)
            phBd(14) = fcData(phPsi, FC_IPNO)   'IPNo
            phBd(15) = val(fcData(phPsi, FC_ADMIN_CHARGES))  'Admin Charges (Borse)
            phBillData(phPsBk) = phBd
            If isBorseP Then
                Dim phDsVal As String: phDsVal = Trim(CStr(fcData(phPsi, 25)))
                If phDsVal <> "" Then dictDocSpec(phPsBk) = phDsVal
            End If
            GoTo NextPhPreScan
        End If

        ' Capture admDoc, discharge, patName from first non-orange row
        If CStr(phBd(0)) = "" Then
            phBd(0) = Trim(CStr(fcData(phPsi, FC_ADMDOC)))
            phBd(1) = fcData(phPsi, FC_DISCHARGE)
            phBd(2) = Trim(CStr(fcData(phPsi, FC_PATNAME)))
        End If

        Dim phPsItemUp As String: phPsItemUp = UCase(phPsItem)
        Dim phIsOnCall As Boolean
        phIsOnCall = (InStr(1, phPsItemUp, "ON CALL") > 0 Or InStr(1, phPsItemUp, "DELIVERY ATTENDANT") > 0)

        ' On Call / Delivery Attendant: accumulate regardless of ServiceName
        ' (matches original logic — checked independently of the Select Case below)
        If phIsOnCall Then
            phBd(4) = val(phBd(4)) + phPsAmt
        End If

        Select Case phPsSvc
            Case SVC_CONSULTATIONS
                If Not phIsOnCall Then
                    Dim phStripped As String: phStripped = StripNamePrefix(phPsItem)
                    If UCase(phStripped) = UCase(CStr(phBd(0))) Then
                        phBd(3) = val(phBd(3)) + phPsAmt
                    Else
                        phBd(5) = val(phBd(5)) + phPsAmt
                    End If
                End If
            Case SVC_RADIOLOGY:  phBd(6) = val(phBd(6)) + phPsAmt
            Case SVC_LABORATORY: phBd(7) = val(phBd(7)) + phPsAmt
            Case SVC_PHARMACY:            phBd(8) = val(phBd(8)) + phPsAmt
            Case SVC_OTHER_CHARGES
                If UCase(phPsItem) = ITEM_PHARMACY_CHARGES Or UCase(phPsItem) = SVC_PHARMACY Then
                    phBd(8) = val(phBd(8)) + phPsAmt
                End If
            Case SVC_PROCEDURE_CHARGES
                If phPsItemUp <> ITEM_MTP And phPsItemUp <> ITEM_HOSPITAL_PKG Then
                    Dim phPdoc As String: phPdoc = UCase(phPsDoc)
                    If phPdoc <> "INHOUSE" And phPdoc <> "SVH DOCTOR" And _
                       phPdoc <> "CASUALTY DOCTOR" And phPdoc <> "RMO" Then
                        If Not phIsOnCall Then
                            phBd(9) = val(phBd(9)) + phPsAmt
                        End If
                    End If
                End If
        End Select
        phBillData(phPsBk) = phBd
        If isBorseP Then
            If UCase(phPsItem) = "ECG" Or InStr(1, UCase(phPsItem), "GLUCOMETER") > 0 Then
                If dictVitaProc.exists(phPsBk) Then
                    dictVitaProc(phPsBk) = val(dictVitaProc(phPsBk)) + phPsAmt
                Else
                    dictVitaProc(phPsBk) = phPsAmt
                End If
            End If
        End If
NextPhPreScan:
    Next phPsi

    ' Build calcArr from pre-scanned data — no inner loop needed
    Dim billKey As Variant
    For Each billKey In dictPhysBills.Keys
        Dim bkStr  As String: bkStr = CStr(billKey)
        If Not phBillData.exists(bkStr) Then GoTo NextBillCalc
        Dim phBd2 As Variant: phBd2 = phBillData(bkStr)
        Dim bkPts  As Variant: bkPts = Split(bkStr, "|")
        Dim bkUHID As String: bkUHID = bkPts(0)
        Dim bkBill As String: bkBill = bkPts(1)

        Dim admDocName   As String:  admDocName = CStr(phBd2(0))
        Dim dischargeVal As Variant: dischargeVal = phBd2(1)
        Dim patNameVal   As String:  patNameVal = CStr(phBd2(2))
        Dim primConsult  As Double:  primConsult = val(phBd2(3))
        Dim onCallPed    As Double:  onCallPed = val(phBd2(4))
        Dim crossVisits  As Double:  crossVisits = val(phBd2(5))
        Dim radiology    As Double:  radiology = val(phBd2(6))
        Dim laboratory   As Double:  laboratory = val(phBd2(7))
        Dim pharmacy     As Double:  pharmacy = val(phBd2(8))
        Dim procedures   As Double:  procedures = val(phBd2(9))
        Dim netAmtTotal  As Double:  netAmtTotal = val(phBd2(10))
        Dim billLOS      As Variant: billLOS = phBd2(11)
        Dim billComp     As String:  billComp = CStr(phBd2(12))
        Dim billBedType  As String:  billBedType = CStr(phBd2(13))

        Dim calcArr(18) As Variant
        calcArr(17) = CStr(phBd2(14))        'IPNo
        calcArr(18) = val(phBd2(15))         'Admin Charges (Borse)
        calcArr(0) = bkUHID:        calcArr(1) = bkBill
        calcArr(2) = dischargeVal:  calcArr(3) = patNameVal
        calcArr(4) = admDocName:    calcArr(5) = primConsult
        calcArr(6) = onCallPed:     calcArr(7) = crossVisits
        calcArr(8) = radiology:     calcArr(9) = laboratory
        calcArr(10) = pharmacy:     calcArr(11) = netAmtTotal
        calcArr(12) = billLOS:      calcArr(13) = billComp
        calcArr(14) = procedures
        calcArr(15) = admDocName    ' Admitting Doctor (same as admDocName = adm doc for PH bills)
        calcArr(16) = billBedType   ' BedType from FinalClean col 25

        dictCalc(bkStr) = calcArr
NextBillCalc:
    Next billKey

    ' Group by physician name
    Dim dictPhysicians As Object
    Set dictPhysicians = CreateObject("Scripting.Dictionary"): dictPhysicians.CompareMode = 1
    Dim dictPhysSpec As Object
    Set dictPhysSpec = CreateObject("Scripting.Dictionary"): dictPhysSpec.CompareMode = 1

    Dim cK As Variant
    For Each cK In dictCalc.Keys
        Dim ca As Variant: ca = dictCalc(cK)
        Dim physName As String: physName = Trim(CStr(ca(4)))
        If physName = "" Then GoTo NextPhysGroup
        If Not dictPhysicians.exists(physName) Then
            Dim newPhysCol As Collection: Set newPhysCol = New Collection
            dictPhysicians.Add physName, newPhysCol
        End If
        dictPhysicians(physName).Add ca
        If isBorseP Then
            If Not dictPhysSpec.exists(physName) Or CStr(dictPhysSpec(physName)) = "" Then
                Dim pgBkStr As String: pgBkStr = CStr(cK)
                If dictDocSpec.exists(pgBkStr) Then
                    dictPhysSpec(physName) = UCase(Trim(CStr(dictDocSpec(pgBkStr))))
                ElseIf Not dictPhysSpec.exists(physName) Then
                    dictPhysSpec(physName) = ""
                End If
            End If
        End If
NextPhysGroup:
    Next cK

    ' Build ordered physician list (Borse: FP/IM first, Ped second, others alphabetical)
    Dim orderedPhysNames() As String
    ReDim orderedPhysNames(0)
    Dim opCount As Long: opCount = 0
    If dictPhysicians.Count > 0 Then
        Dim opTempK As Variant, opSpec As String
        If isBorseP Then
            ' Pass 1: Family Physician and Internal Medicine
            For Each opTempK In dictPhysicians.Keys
                opSpec = IIf(dictPhysSpec.exists(CStr(opTempK)), CStr(dictPhysSpec(CStr(opTempK))), "")
                If opSpec = "FAMILY PHYSICIAN" Or opSpec = "INTERNAL MEDICINE" Then
                    ReDim Preserve orderedPhysNames(opCount)
                    orderedPhysNames(opCount) = CStr(opTempK): opCount = opCount + 1
                End If
            Next opTempK
            ' Pass 2: Pediatrician
            For Each opTempK In dictPhysicians.Keys
                opSpec = IIf(dictPhysSpec.exists(CStr(opTempK)), CStr(dictPhysSpec(CStr(opTempK))), "")
                If opSpec = "PEDIATRICIAN" Or opSpec = "PAEDIATRICIAN" Then
                    ReDim Preserve orderedPhysNames(opCount)
                    orderedPhysNames(opCount) = CStr(opTempK): opCount = opCount + 1
                End If
            Next opTempK
            ' Pass 3: Others — collect then sort by DocSpeciality, then doctor name within same speciality
            Dim opOtherArr() As String
            Dim opOtherSpecArr() As String
            ReDim opOtherArr(0)
            ReDim opOtherSpecArr(0)
            Dim opOtherCount As Long: opOtherCount = 0
            For Each opTempK In dictPhysicians.Keys
                opSpec = IIf(dictPhysSpec.exists(CStr(opTempK)), CStr(dictPhysSpec(CStr(opTempK))), "")
                If opSpec <> "FAMILY PHYSICIAN" And opSpec <> "INTERNAL MEDICINE" And opSpec <> "PEDIATRICIAN" And opSpec <> "PAEDIATRICIAN" Then
                    ReDim Preserve opOtherArr(opOtherCount)
                    ReDim Preserve opOtherSpecArr(opOtherCount)
                    opOtherArr(opOtherCount) = CStr(opTempK)
                    opOtherSpecArr(opOtherCount) = opSpec
                    opOtherCount = opOtherCount + 1
                End If
            Next opTempK
            If opOtherCount > 1 Then
                Dim opSwp As Boolean, opSi As Long, opTmp As String, opTmpSpec As String
                Dim sortKeyA As String, sortKeyB As String
                Do
                    opSwp = False
                    For opSi = 0 To opOtherCount - 2
                        sortKeyA = UCase(opOtherSpecArr(opSi)) & "|" & UCase(opOtherArr(opSi))
                        sortKeyB = UCase(opOtherSpecArr(opSi + 1)) & "|" & UCase(opOtherArr(opSi + 1))
                        If sortKeyA > sortKeyB Then
                            opTmp = opOtherArr(opSi): opOtherArr(opSi) = opOtherArr(opSi + 1): opOtherArr(opSi + 1) = opTmp
                            opTmpSpec = opOtherSpecArr(opSi): opOtherSpecArr(opSi) = opOtherSpecArr(opSi + 1): opOtherSpecArr(opSi + 1) = opTmpSpec
                            opSwp = True
                        End If
                    Next opSi
                Loop While opSwp
            End If
            Dim opOi As Long
            For opOi = 0 To opOtherCount - 1
                ReDim Preserve orderedPhysNames(opCount)
                orderedPhysNames(opCount) = opOtherArr(opOi): opCount = opCount + 1
            Next opOi
        Else
            ReDim orderedPhysNames(dictPhysicians.Count - 1)
            Dim opFillI As Long: opFillI = 0
            For Each opTempK In dictPhysicians.Keys
                orderedPhysNames(opFillI) = CStr(opTempK): opFillI = opFillI + 1
            Next opTempK
            opCount = dictPhysicians.Count
        End If
    End If

    ' =============================================
    ' SECTION 1: PHYSICIAN PAYOUTS (MAIN)
    ' Row 1 = col headers (frozen), Row 2 = section banner
    ' =============================================
    Dim writeRow As Long: writeRow = 1

    Dim physHdr As Variant
    physHdr = GetPhysicianPayoutHeaders(GetCurrentHospitalSystem())
    Call WriteColHeaders(wsP, writeRow, physHdr)

    ' Freeze row 1
    wsP.Activate
    wsP.Rows(2).Select
    ActiveWindow.FreezePanes = True
    wsP.Cells(writeRow, 1).Select

    Dim physKey As Variant, physSrNo As Long, physCol As Collection, pr As Variant
    physSrNo = 1
    Dim opOutIdx As Long
    For opOutIdx = 0 To opCount - 1
        physKey = orderedPhysNames(opOutIdx)
        Set physCol = dictPhysicians(physKey)
        Dim phTS As Long: phTS = writeRow

        ' Bucket sort: White -> Yellow -> Purple -> Blue
        Dim phBkt(1) As Collection
        Dim phBktI As Long
        For phBktI = 0 To 1: Set phBkt(phBktI) = New Collection: Next phBktI
        For Each pr In physCol
            phBkt(GetHighlightBucket(CStr(pr(1)), CStr(pr(13)))).Add pr
        Next pr

        For phBktI = 0 To 1
            For Each pr In phBkt(phBktI)
                wsP.Cells(writeRow, 1).Value = physSrNo
                wsP.Cells(writeRow, 2).Value = pr(0):  wsP.Cells(writeRow, 3).Value = pr(17):  wsP.Cells(writeRow, 4).Value = pr(1)
                wsP.Cells(writeRow, 5).Value = pr(2):  wsP.Cells(writeRow, 6).Value = pr(3)
                wsP.Cells(writeRow, 7).Value = pr(4)   ' F = Physician Name
                wsP.Cells(writeRow, 8).Value = pr(15)  ' G = Admitting Doctor
                wsP.Cells(writeRow, 9).Value = Round(pr(5), 0):  wsP.Cells(writeRow, 10).Value = Round(pr(6), 0)
                wsP.Cells(writeRow, 11).Value = Round(pr(7), 0): wsP.Cells(writeRow, 12).Value = Round(pr(8), 0)
                wsP.Cells(writeRow, 13).Value = Round(pr(9), 0)  ' L = Laboratory
                wsP.Cells(writeRow, 14).Value = Round(pr(10), 0) ' M = Pharmacy
                wsP.Cells(writeRow, 15).Value = Round(pr(14), 0) ' N = Procedures
                Dim shareableNet As Double
                Dim nc2 As Long
                If isBorseP Then
                    Dim vitaProcAmt As Double: vitaProcAmt = 0
                    Dim vpKey As String: vpKey = CStr(pr(0)) & "|" & CStr(pr(1))
                    If dictVitaProc.exists(vpKey) Then vitaProcAmt = val(dictVitaProc(vpKey))
                    If vitaProcAmt > 0 Then wsP.Cells(writeRow, 16).Value = Round(vitaProcAmt, 0)
                    If val(pr(18)) <> 0 Then wsP.Cells(writeRow, 17).Value = Round(pr(18), 0) ' Q = Admin Charges
                    wsP.Cells(writeRow, 18).Value = Round(pr(11), 0)           ' R = Net Amount
                    ' S = Shareable Net = Net Amount - SUM(I:Q)
                    shareableNet = pr(11) - pr(5) - pr(6) - pr(7) - pr(8) - pr(9) - pr(10) - pr(14) - vitaProcAmt - val(pr(18))
                    wsP.Cells(writeRow, 19).Formula = "=R" & writeRow & "-SUM(I" & writeRow & ":Q" & writeRow & ")"
                    ' T = System Doc Share — doctor-level speciality used (more reliable than per-bill lookup)
                    Dim physDocSpec As String: physDocSpec = ""
                    If dictPhysSpec.exists(CStr(physKey)) Then physDocSpec = CStr(dictPhysSpec(CStr(physKey)))
                    Dim sysDocShare As Double
                    If physDocSpec = "FAMILY PHYSICIAN" Or physDocSpec = "INTERNAL MEDICINE" Then
                        wsP.Cells(writeRow, 20).Formula = "=ROUND(S" & writeRow & "*0.25,0)"
                        sysDocShare = Round(shareableNet * 0.25, 0)
                    ElseIf physDocSpec = "PEDIATRICIAN" Or physDocSpec = "PAEDIATRICIAN" Then
                        If val(pr(6)) > 0 Then
                            wsP.Cells(writeRow, 20).Formula = "=ROUND(J" & writeRow & "+I" & writeRow & "*0.7,0)"
                            sysDocShare = Round(val(pr(6)) + val(pr(5)) * 0.7, 0)
                        Else
                            wsP.Cells(writeRow, 20).Formula = "=ROUND(I" & writeRow & ",0)"
                            sysDocShare = Round(val(pr(5)), 0)
                        End If
                    Else
                        wsP.Cells(writeRow, 20).Formula = "=ROUND(I" & writeRow & ",0)"
                        sysDocShare = Round(val(pr(5)), 0)
                    End If
                    wsP.Cells(writeRow, 21).Value = sysDocShare               ' U = Final Payout (copy of T)
                    wsP.Cells(writeRow, 21).Font.Italic = True
                    wsP.Cells(writeRow, 21).NumberFormat = "#,##0"
                    wsP.Cells(writeRow, 22).Value = IIf(dictDocSpec.exists(vpKey), CStr(dictDocSpec(vpKey)), "")  ' V = Doc Speciality
                    wsP.Cells(writeRow, 23).Value = pr(16)  ' W = BedType
                    wsP.Cells(writeRow, 24).Value = pr(12)  ' X = LOS
                    wsP.Cells(writeRow, 25).Value = pr(13)  ' Y = Company Name
                    wsP.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                    For nc2 = 9 To 20
                        If IsNumeric(wsP.Cells(writeRow, nc2).Value) Then wsP.Cells(writeRow, nc2).NumberFormat = "#,##0"
                    Next nc2
                    Call ApplySPRowHighlight(wsP, writeRow, CStr(pr(1)), CStr(pr(13)), 25, pr(12))
                    If IsNumeric(pr(12)) Then If CDbl(pr(12)) <= 1 Then wsP.Cells(writeRow, 24).Font.Bold = True
                Else
                    wsP.Cells(writeRow, 16).Value = Round(pr(11), 0) ' O = Net Amount
                    ' P(16) = Shareable Net = O - J(CrossVisits) - M(Pharmacy) - N(Procedures)
                    shareableNet = pr(11) - pr(7) - pr(10) - pr(14)
                    wsP.Cells(writeRow, 17).Value = Round(shareableNet, 0)
                    ' Q(17) = System Doc Share = physician pct of Shareable Net Amount
                    wsP.Cells(writeRow, 18).Value = Round(shareableNet * GetCurrentPhysicianPct(), 0)
                    ' R(18) = Final Doc Share — copy of Q, italic, always colourless
                    wsP.Cells(writeRow, 19).Value = Round(shareableNet * GetCurrentPhysicianPct(), 0)
                    wsP.Cells(writeRow, 19).Font.Italic = True
                    wsP.Cells(writeRow, 19).NumberFormat = "#,##0"
                    ' Cols 20-22: Basic Crosscheck, Referral Status, Final Payout — blank (manual entry)
                    wsP.Cells(writeRow, 23).Value = pr(16) ' V = BedType
                    wsP.Cells(writeRow, 24).Value = pr(12) ' W = LOS
                    wsP.Cells(writeRow, 25).Value = pr(13) ' X = Company Name
                    wsP.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                    For nc2 = 8 To 17
                        If IsNumeric(wsP.Cells(writeRow, nc2).Value) Then
                            wsP.Cells(writeRow, nc2).NumberFormat = "#,##0"
                        End If
                    Next nc2
                    Call ApplySPRowHighlight(wsP, writeRow, CStr(pr(1)), CStr(pr(13)), PH_COLS, pr(12))
                    If IsNumeric(pr(12)) Then If CDbl(pr(12)) <= 1 Then wsP.Cells(writeRow, 24).Font.Bold = True
                    ' R(18) = colour follows ApplySPRowHighlight (no clear — intentional)
                    ' U(21) = always white/uncoloured (manual entry column)
                    wsP.Cells(writeRow, 22).Interior.ColorIndex = xlColorIndexNone
                End If
                writeRow = writeRow + 1: physSrNo = physSrNo + 1
            Next pr
        Next phBktI

    Next opOutIdx

    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsP.Delete
        Application.DisplayAlerts = True
        GoTo PhysCleanup
    End If

    Dim phCols As Long: phCols = IIf(isBorseP, 25, PH_COLS)
    Call ApplyBorders(wsP, 3, writeRow - 1, phCols)
    If isBorseP Then
        Call ApplyThickOutsideBorder(wsP, 1, writeRow - 1, 20, 21)
    Else
        Call ApplyThickOutsideBorder(wsP, 1, writeRow - 1, 18, 22)
    End If

    If isBorseP Then
        Call ApplyStdColWidths(wsP, 25, 20)
    Else
        Call ApplyStdColWidths(wsP, PH_COLS, 18)
    End If
    wsP.Cells(1, 1).Select: wsP.Activate

PhysCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub
' =====================================================
' PHYS.CROSSVISITS
' Layout (13 cols):
'   A=Sr.No B=UHID C=Bill D=Discharge E=PatName
'   F=Consultant G=AdmDoc H=System Doc Share
'   I=Final Doc Share J=BedType K=LOS L=Company M=(blank)
' =====================================================
Sub CreatePhysCrossVisits()

    Dim wsF As Worksheet, wsCV As Worksheet
    Dim lastRowF As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0
    If wsF Is Nothing Then
        MsgBox "FinalClean not found.", vbExclamation, "Phys.CrossVisits"
        GoTo CVCleanup
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_PHYS_CROSSVISITS).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsCV = GetTargetWB().Sheets.Add
    wsCV.name = SHEET_PHYS_CROSSVISITS
    wsCV.Tab.Color = GetCurrentTabColor(SHEET_PHYS_CROSSVISITS)

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row
    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    ' Build exclusion set
    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict
    Dim dictExclude As Object: Set dictExclude = CreateObject("Scripting.Dictionary"): dictExclude.CompareMode = 1
    Dim phCk As Variant
    For Each phCk In dictClass.Keys
        Dim phClass As String: phClass = CStr(dictClass(phCk))
        If phClass = BCLASS_SP Or phClass = BCLASS_PP Or phClass = BCLASS_HMP Or phClass = BCLASS_ED Or phClass = BCLASS_IVF Then
            dictExclude(CStr(phCk)) = True
        End If
    Next phCk

    ' Build phBillData for LOS/Comp/BedType
    Dim phBillData As Object: Set phBillData = CreateObject("Scripting.Dictionary"): phBillData.CompareMode = 1
    Dim phPsi As Long
    For phPsi = 2 To lastRowF
        Dim phPsBk As String
        phPsBk = Trim(CStr(fcData(phPsi, FC_UHID))) & "|" & Trim(CStr(fcData(phPsi, FC_BILLNO)))
        If phPsBk = "|" Then GoTo NextCVPS
        If dictExclude.exists(phPsBk) Then GoTo NextCVPS
        If Trim(CStr(fcData(phPsi, FC_SVCNAME))) = "" And Trim(CStr(fcData(phPsi, FC_UHID))) <> "" Then
            If Not phBillData.exists(phPsBk) Then
                Dim bd(13) As Variant
                Dim bdi As Long: For bdi = 0 To 13: bd(bdi) = 0: Next bdi
                bd(0) = "": bd(12) = ""
                bd(11) = val(fcData(phPsi, FC_LOS))
                bd(12) = FirstWord(CStr(fcData(phPsi, FC_COMP)))
                bd(13) = fcData(phPsi, FC_BEDTYPE)
                phBillData(phPsBk) = bd
            End If
        End If
NextCVPS:
    Next phPsi

    ' Write header
    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsCV, writeRow, GetCurrentHeaders(SHEET_PHYS_CROSSVISITS))
    wsCV.Activate: wsCV.Rows(2).Select: ActiveWindow.FreezePanes = True
    wsCV.Cells(1, 1).Select

    ' Build CV dict (same logic as original section 2)
    Dim dictCV As Object: Set dictCV = CreateObject("Scripting.Dictionary"): dictCV.CompareMode = 1
    Dim dictCVConsult As Object: Set dictCVConsult = CreateObject("Scripting.Dictionary"): dictCVConsult.CompareMode = 1
    Dim cvRow As Long
    For cvRow = 2 To lastRowF
        Dim cvU As String: cvU = Trim(CStr(fcData(cvRow, FC_UHID)))
        Dim cvB As String: cvB = Trim(CStr(fcData(cvRow, FC_BILLNO)))
        If cvU = "" Then GoTo NextCVRow2
        If Not BillPassesFilter(cvB) Then GoTo NextCVRow2
        Dim cvKey As String: cvKey = cvU & "|" & cvB
        If dictExclude.exists(cvKey) Then GoTo NextCVRow2
        If Trim(UCase(CStr(fcData(cvRow, FC_SVCNAME)))) <> SVC_CONSULTATIONS Then GoTo NextCVRow2
        Dim cvItemNm As String: cvItemNm = Trim(CStr(fcData(cvRow, FC_ITEMNAME)))
        Dim cvAdmDoc As String: cvAdmDoc = Trim(CStr(fcData(cvRow, FC_ADMDOC)))
        Dim cvAmt As Double: cvAmt = val(fcData(cvRow, FC_NETAMT))
        Dim cvStripped As String: cvStripped = StripNamePrefix(cvItemNm)
        If InStr(1, UCase(cvItemNm), "ON CALL") > 0 Then GoTo NextCVRow2
        If InStr(1, UCase(cvItemNm), "DELIVERY ATTENDANT") > 0 Then GoTo NextCVRow2
        If UCase(cvStripped) = UCase(cvAdmDoc) Then GoTo NextCVRow2
        If cvAmt <= 0 Then GoTo NextCVRow2
        Dim cvLOS As Variant: cvLOS = ""
        Dim cvComp As String: cvComp = ""
        Dim cvBedT As String: cvBedT = ""
        If phBillData.exists(cvKey) Then
            Dim cvBd As Variant: cvBd = phBillData(cvKey)
            cvLOS = cvBd(11): cvComp = CStr(cvBd(12)): cvBedT = CStr(cvBd(13))
        End If
        Dim cvDk As String: cvDk = cvU & "|" & cvB & "|" & cvStripped
        If dictCV.exists(cvDk) Then
            Dim existArr As Variant: existArr = dictCV(cvDk)
            existArr(5) = existArr(5) + cvAmt
            dictCV(cvDk) = existArr
        Else
            Dim cvArr(10) As Variant
            cvArr(0) = cvU: cvArr(1) = cvB
            cvArr(10) = fcData(cvRow, FC_IPNO)   'IPNo
            cvArr(2) = fcData(cvRow, FC_DISCHARGE)
            cvArr(3) = Trim(CStr(fcData(cvRow, FC_PATNAME)))
            cvArr(4) = cvStripped: cvArr(5) = cvAmt
            cvArr(6) = cvLOS: cvArr(7) = cvComp
            cvArr(8) = cvAdmDoc: cvArr(9) = cvBedT
            dictCV(cvDk) = cvArr
            If Not dictCVConsult.exists(cvStripped) Then
                Dim newCVCol As Collection: Set newCVCol = New Collection
                dictCVConsult.Add cvStripped, newCVCol
            End If
            dictCVConsult(cvStripped).Add cvDk
        End If
NextCVRow2:
    Next cvRow

    Dim cvCK As Variant, cvSrNo As Long, cvKL As Collection, cvD As Variant, cvData As Variant
    cvSrNo = 1
    For Each cvCK In dictCVConsult.Keys
        Set cvKL = dictCVConsult(cvCK)
        Dim cvGS As Long: cvGS = writeRow
        Dim cvBkt(1) As Collection
        Dim cvBktI As Long
        For cvBktI = 0 To 1: Set cvBkt(cvBktI) = New Collection: Next cvBktI
        For Each cvD In cvKL
            cvData = dictCV(CStr(cvD))
            cvBkt(GetHighlightBucket(CStr(cvData(1)), CStr(cvData(7)))).Add cvD
        Next cvD
        For cvBktI = 0 To 1
            For Each cvD In cvBkt(cvBktI)
                cvData = dictCV(CStr(cvD))
                Dim crossAmt As Double: crossAmt = cvData(5)
                wsCV.Cells(writeRow, 1).Value = cvSrNo
                wsCV.Cells(writeRow, 2).Value = cvData(0): wsCV.Cells(writeRow, 3).Value = cvData(10): wsCV.Cells(writeRow, 4).Value = cvData(1)
                wsCV.Cells(writeRow, 5).Value = cvData(2): wsCV.Cells(writeRow, 6).Value = cvData(3)
                wsCV.Cells(writeRow, 7).Value = cvData(4)   ' F = Consultant Name
                wsCV.Cells(writeRow, 8).Value = cvData(8)   ' G = Admitting Doctor
                wsCV.Cells(writeRow, 9).Value = Round(crossAmt, 0)   ' H = System Doc Share
                wsCV.Cells(writeRow, 10).Value = Round(crossAmt, 0)   ' I = Final Doc Share (italic)
                wsCV.Cells(writeRow, 10).Font.Italic = True
                wsCV.Cells(writeRow, 11).Value = cvData(9)  ' J = BedType
                wsCV.Cells(writeRow, 12).Value = cvData(6)  ' K = LOS
                wsCV.Cells(writeRow, 13).Value = cvData(7)  ' L = Company Name
                ' Col 13 (M) = blank
                wsCV.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                wsCV.Cells(writeRow, 9).NumberFormat = "#,##0"
                wsCV.Cells(writeRow, 10).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsCV, writeRow, CStr(cvData(1)), CStr(cvData(7)), 13, cvData(6))
                If IsNumeric(cvData(6)) Then If CDbl(cvData(6)) <= 1 Then wsCV.Cells(writeRow, 12).Font.Bold = True
                wsCV.Cells(writeRow, 10).Interior.ColorIndex = xlColorIndexNone
                wsCV.Cells(writeRow, 14).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: cvSrNo = cvSrNo + 1
            Next cvD
        Next cvBktI
    Next cvCK
    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsCV.Delete
        Application.DisplayAlerts = True
        GoTo CVCleanup
    End If

    Call ApplyBorders(wsCV, 3, writeRow - 1, 14)
    Call ApplyThickOutsideBorder(wsCV, 1, writeRow - 1, 10, 11)

    Call ApplyStdColWidths(wsCV, 14, 9)
    wsCV.Cells(1, 1).Select: wsCV.Activate

CVCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub
' =====================================================
' PHYS.PROCEDURES
' Layout (13 cols):
'   A=Sr.No B=UHID C=Bill D=Discharge E=PatName
'   F=Doctor G=AdmDoc H=Procedure I=Procedure Charges
'   J=Final Doc Share K=BedType L=LOS M=Company
' =====================================================
Sub CreatePhysProc()

    Dim wsF As Worksheet, wsPP As Worksheet
    Dim lastRowF As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0
    If wsF Is Nothing Then
        MsgBox "FinalClean not found.", vbExclamation, "Phys.Procedures"
        GoTo PhysProcCleanup
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_PHYS_PROC).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsPP = GetTargetWB().Sheets.Add
    wsPP.name = SHEET_PHYS_PROC
    wsPP.Tab.Color = GetCurrentTabColor(SHEET_PHYS_PROC)

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row
    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    ' Build exclusion set
    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict
    Dim dictExclude As Object: Set dictExclude = CreateObject("Scripting.Dictionary"): dictExclude.CompareMode = 1
    Dim phCk As Variant
    For Each phCk In dictClass.Keys
        Dim phClass As String: phClass = CStr(dictClass(phCk))
        If phClass = BCLASS_SP Or phClass = BCLASS_PP Or phClass = BCLASS_HMP Or phClass = BCLASS_ED Or phClass = BCLASS_IVF Then
            dictExclude(CStr(phCk)) = True
        End If
    Next phCk

    ' Build phBillData for LOS/Comp/BedType from orange summary rows
    Dim phBillData As Object: Set phBillData = CreateObject("Scripting.Dictionary"): phBillData.CompareMode = 1
    Dim phPsi As Long
    For phPsi = 2 To lastRowF
        Dim ppPsBk As String
        ppPsBk = Trim(CStr(fcData(phPsi, FC_UHID))) & "|" & Trim(CStr(fcData(phPsi, FC_BILLNO)))
        If ppPsBk = "|" Then GoTo NextPPPS
        If dictExclude.exists(ppPsBk) Then GoTo NextPPPS
        If Trim(CStr(fcData(phPsi, FC_SVCNAME))) = "" And Trim(CStr(fcData(phPsi, FC_UHID))) <> "" Then
            If Not phBillData.exists(ppPsBk) Then
                Dim bd2(2) As Variant
                bd2(0) = val(fcData(phPsi, FC_LOS))
                bd2(1) = FirstWord(CStr(fcData(phPsi, FC_COMP)))
                bd2(2) = CStr(fcData(phPsi, FC_BEDTYPE))
                phBillData(ppPsBk) = bd2
            End If
        End If
NextPPPS:
    Next phPsi

    ' Header
    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsPP, writeRow, GetCurrentHeaders(SHEET_PHYS_PROC))
    wsPP.Activate: wsPP.Rows(2).Select: ActiveWindow.FreezePanes = True
    wsPP.Cells(1, 1).Select

    ' Build procedure dict (same logic as original section 3)
    Dim dictPhysProcDocs As Object: Set dictPhysProcDocs = CreateObject("Scripting.Dictionary"): dictPhysProcDocs.CompareMode = 1
    Dim pprocRow As Long
    For pprocRow = 2 To lastRowF
        Dim pprocU As String: pprocU = Trim(CStr(fcData(pprocRow, FC_UHID)))
        Dim pprocB As String: pprocB = Trim(CStr(fcData(pprocRow, FC_BILLNO)))
        If pprocU = "" Then GoTo NextPhysProcRow2
        If Not BillPassesFilter(pprocB) Then GoTo NextPhysProcRow2
        Dim pprocKey As String: pprocKey = pprocU & "|" & pprocB
        If dictExclude.exists(pprocKey) Then GoTo NextPhysProcRow2
        If Trim(UCase(CStr(fcData(pprocRow, FC_SVCNAME)))) <> SVC_PROCEDURE_CHARGES Then GoTo NextPhysProcRow2
        Dim pprocDoc As String: pprocDoc = Trim(CStr(fcData(pprocRow, FC_PERFDOC)))
        If UCase(pprocDoc) = "INHOUSE" Then GoTo NextPhysProcRow2
        If UCase(pprocDoc) = "SVH DOCTOR" Then GoTo NextPhysProcRow2
        If UCase(pprocDoc) = "CASUALTY DOCTOR" Then GoTo NextPhysProcRow2
        If UCase(pprocDoc) = "RMO" Then GoTo NextPhysProcRow2
        If Trim(UCase(CStr(fcData(pprocRow, FC_ITEMNAME)))) = ITEM_HOSPITAL_PKG Then GoTo NextPhysProcRow2
        Dim pprocAmt As Double: pprocAmt = val(fcData(pprocRow, FC_NETAMT))
        If pprocAmt = 0 Then GoTo NextPhysProcRow2
        Dim ppLOS As Variant: ppLOS = ""
        Dim ppComp As String: ppComp = ""
        Dim ppBedT As String: ppBedT = ""
        If phBillData.exists(pprocKey) Then
            Dim ppBd2 As Variant: ppBd2 = phBillData(pprocKey)
            ppLOS = ppBd2(0): ppComp = ppBd2(1): ppBedT = ppBd2(2)
        End If
        Dim pprocRD(11) As Variant
        pprocRD(0) = pprocU: pprocRD(1) = pprocB
        pprocRD(11) = fcData(pprocRow, FC_IPNO)   'IPNo
        pprocRD(2) = fcData(pprocRow, FC_DISCHARGE)
        pprocRD(3) = fcData(pprocRow, FC_PATNAME)
        pprocRD(4) = pprocDoc
        pprocRD(5) = Trim(CStr(fcData(pprocRow, FC_ITEMNAME)))
        pprocRD(6) = pprocAmt
        pprocRD(7) = ppLOS: pprocRD(8) = ppComp
        pprocRD(9) = Trim(CStr(fcData(pprocRow, FC_ADMDOC)))
        pprocRD(10) = ppBedT
        If Not dictPhysProcDocs.exists(pprocDoc) Then
            Dim newPhysProcCol As Collection: Set newPhysProcCol = New Collection
            dictPhysProcDocs.Add pprocDoc, newPhysProcCol
        End If
        dictPhysProcDocs(pprocDoc).Add pprocRD
NextPhysProcRow2:
    Next pprocRow

    Dim physProcDocKey As Variant, physProcDCol As Collection
    Dim physProcRd As Variant, physProcSrNo As Long
    physProcSrNo = 1
    For Each physProcDocKey In dictPhysProcDocs.Keys
        Set physProcDCol = dictPhysProcDocs(physProcDocKey)
        Dim physProcTS As Long: physProcTS = writeRow
        Dim ppBkt(1) As Collection
        Dim ppBktI As Long
        For ppBktI = 0 To 1: Set ppBkt(ppBktI) = New Collection: Next ppBktI
        For Each physProcRd In physProcDCol
            ppBkt(GetHighlightBucket(CStr(physProcRd(1)), CStr(physProcRd(8)))).Add physProcRd
        Next physProcRd
        For ppBktI = 0 To 1
            For Each physProcRd In ppBkt(ppBktI)
                wsPP.Cells(writeRow, 1).Value = physProcSrNo
                wsPP.Cells(writeRow, 2).Value = physProcRd(0): wsPP.Cells(writeRow, 3).Value = physProcRd(11): wsPP.Cells(writeRow, 4).Value = physProcRd(1)
                wsPP.Cells(writeRow, 5).Value = physProcRd(2): wsPP.Cells(writeRow, 6).Value = physProcRd(3)
                wsPP.Cells(writeRow, 7).Value = physProcRd(4)   ' F = Doctor Name
                wsPP.Cells(writeRow, 8).Value = physProcRd(9)   ' G = Admitting Doctor
                wsPP.Cells(writeRow, 9).Value = physProcRd(5)   ' H = Procedure Name
                wsPP.Cells(writeRow, 10).Value = Round(val(physProcRd(6)), 0)   ' I = Procedure Charges
                ' J(10) = Final Doc Share — copy of I, italic
                wsPP.Cells(writeRow, 11).Value = Round(val(physProcRd(6)), 0)
                wsPP.Cells(writeRow, 11).Font.Italic = True
                wsPP.Cells(writeRow, 12).Value = physProcRd(10) ' K = BedType (missing from pprocRD — use blank)
                wsPP.Cells(writeRow, 13).Value = physProcRd(7)  ' L = LOS
                wsPP.Cells(writeRow, 14).Value = physProcRd(8)  ' M = Company Name
                wsPP.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                wsPP.Cells(writeRow, 10).NumberFormat = "#,##0"
                wsPP.Cells(writeRow, 11).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsPP, writeRow, CStr(physProcRd(1)), CStr(physProcRd(8)), 13, physProcRd(7))
                If IsNumeric(physProcRd(7)) Then If CDbl(physProcRd(7)) <= 1 Then wsPP.Cells(writeRow, 13).Font.Bold = True
                wsPP.Cells(writeRow, 11).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: physProcSrNo = physProcSrNo + 1
            Next physProcRd
        Next ppBktI
    Next physProcDocKey
    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsPP.Delete
        Application.DisplayAlerts = True
        GoTo PhysProcCleanup
    End If

    Call ApplyBorders(wsPP, 3, writeRow - 1, 14)
    Call ApplyThickOutsideBorder(wsPP, 1, writeRow - 1, 10, 11)

    Call ApplyStdColWidths(wsPP, 14, 10)
    wsPP.Cells(1, 1).Select: wsPP.Activate

PhysProcCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub
' =====================================================
' CONSULTATIONS (Aundh)
' Consolidates Phys.CrossVisits + Phys.Primary + Builtup Consultations
' into one sheet keyed by UHID+BillNo across all three sources.
' Layout (15 cols):
'   A=Sr.No  B=UHID  C=IPNo  D=Bill No  E=Discharge Date  F=Patient Name
'   G=Performing Doctor  H=Admitting Doctor
'   I=System Doc Share  J=Final Payout  K=Net Amount
'   L=BedType  M=LOS  N=Company Name  O=Type
' Type values: CrossVisits | Primary | Builtup
' =====================================================
Sub CreateConsultations()
    Dim wsF As Worksheet, wsC As Worksheet
    Dim lastRowF As Long, i As Long

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0
    If wsF Is Nothing Then
        MsgBox "FinalClean not found.", vbExclamation, SHEET_CONSULTATIONS
        GoTo ConsAllCleanup
    End If

    On Error Resume Next
    Application.DisplayAlerts = False
    GetTargetWB().Sheets(SHEET_CONSULTATIONS).Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsC = GetTargetWB().Sheets.Add
    wsC.Name = SHEET_CONSULTATIONS
    wsC.Tab.Color = GetCurrentTabColor(SHEET_CONSULTATIONS)

    lastRowF = wsF.Cells(wsF.Rows.Count, FC_UHID).End(xlUp).Row
    Dim fcData As Variant
    fcData = wsF.Range(wsF.Cells(1, 1), wsF.Cells(lastRowF, FC_COMP)).Value

    Call EnsureClassification(wsF, lastRowF)
    Dim dictClass As Object: Set dictClass = gClassDict

    ' Build exclusion set (non-PH, non-SP) and SP bill set
    Dim dictExclude As Object: Set dictExclude = CreateObject("Scripting.Dictionary"): dictExclude.CompareMode = 1
    Dim dictSPBills As Object: Set dictSPBills = CreateObject("Scripting.Dictionary"): dictSPBills.CompareMode = 1
    Dim caCk As Variant
    For Each caCk In dictClass.Keys
        Dim caClass As String: caClass = CStr(dictClass(caCk))
        If caClass = BCLASS_SP Or caClass = BCLASS_PP Or caClass = BCLASS_HMP _
           Or caClass = BCLASS_ED Or caClass = BCLASS_IVF Then
            dictExclude(CStr(caCk)) = True
        End If
        If caClass = BCLASS_SP Then dictSPBills(CStr(caCk)) = True
    Next caCk

    ' Pre-scan: PH bill-level data from orange summary rows + data rows
    ' phInfo(key): 0=netAmt 1=LOS 2=comp 3=bedType 4=IPNo 5=admDoc 6=discharge 7=patName
    Dim phInfo As Object: Set phInfo = CreateObject("Scripting.Dictionary"): phInfo.CompareMode = 1
    ' dictSumRow: first orange summary row index per SP bill (for Builtup LOS/comp/bedType)
    Dim dictSumRow As Object: Set dictSumRow = CreateObject("Scripting.Dictionary"): dictSumRow.CompareMode = 1

    Dim caPreI As Long
    For caPreI = 2 To lastRowF
        Dim caPsBk As String
        caPsBk = Trim(CStr(fcData(caPreI, FC_UHID))) & "|" & Trim(CStr(fcData(caPreI, FC_BILLNO)))
        If caPsBk = "|" Then GoTo NextCAPre

        ' SP bills: record first orange summary row, then skip PH processing
        If dictSPBills.exists(caPsBk) Then
            If Trim(CStr(fcData(caPreI, FC_SVCNAME))) = "" And Trim(CStr(fcData(caPreI, FC_UHID))) <> "" Then
                If Not dictSumRow.exists(caPsBk) Then dictSumRow(caPsBk) = caPreI
            End If
            GoTo NextCAPre
        End If

        ' PH bills only past here
        If dictExclude.exists(caPsBk) Then GoTo NextCAPre
        If Not phInfo.exists(caPsBk) Then
            Dim phBd(7) As Variant
            phBd(0) = 0: phBd(1) = "": phBd(2) = "": phBd(3) = ""
            phBd(4) = "": phBd(5) = "": phBd(6) = "": phBd(7) = ""
            phInfo(caPsBk) = phBd
        End If
        Dim phBdv As Variant: phBdv = phInfo(caPsBk)
        If Trim(CStr(fcData(caPreI, FC_SVCNAME))) = "" And Trim(CStr(fcData(caPreI, FC_UHID))) <> "" Then
            phBdv(0) = val(fcData(caPreI, FC_NETAMT))
            phBdv(1) = val(fcData(caPreI, FC_LOS))
            phBdv(2) = FirstWord(CStr(fcData(caPreI, FC_COMP)))
            phBdv(3) = CStr(fcData(caPreI, FC_BEDTYPE))
            phBdv(4) = fcData(caPreI, FC_IPNO)
        Else
            If CStr(phBdv(5)) = "" Then
                phBdv(5) = Trim(CStr(fcData(caPreI, FC_ADMDOC)))
                phBdv(6) = fcData(caPreI, FC_DISCHARGE)
                phBdv(7) = Trim(CStr(fcData(caPreI, FC_PATNAME)))
            End If
        End If
        phInfo(caPsBk) = phBdv
NextCAPre:
    Next caPreI

    ' IP Bill net amounts for Builtup rows
    Dim dictIPNet As Object: Set dictIPNet = BuildIPNetAmountDict()

    ' CrossVisit entries: key = UHID|BillNo|ConsultantName
    '   0=UHID 1=BillNo 2=IPNo 3=Discharge 4=PatName 5=Consultant 6=AdmDoc
    '   7=Amount 8=NetAmt 9=LOS 10=Comp 11=BedType
    Dim dictCVEntry As Object: Set dictCVEntry = CreateObject("Scripting.Dictionary"): dictCVEntry.CompareMode = 1
    Dim dictCVGroup As Object: Set dictCVGroup = CreateObject("Scripting.Dictionary"): dictCVGroup.CompareMode = 1

    ' Primary entries: key = UHID|BillNo
    '   0=UHID 1=BillNo 2=IPNo 3=Discharge 4=PatName 5=PhysName 6=AdmDoc
    '   7=PrimConsultAmt 8=NetAmt 9=LOS 10=Comp 11=BedType
    Dim dictPrimEntry As Object: Set dictPrimEntry = CreateObject("Scripting.Dictionary"): dictPrimEntry.CompareMode = 1
    Dim dictPrimGroup As Object: Set dictPrimGroup = CreateObject("Scripting.Dictionary"): dictPrimGroup.CompareMode = 1

    ' Builtup entries: key = UHID|BillNo|ConsultantName
    '   0=UHID 1=BillNo 2=IPNo 3=Discharge 4=PatName 5=Consultant 6=AdmDoc
    '   7=Amount 8=NetAmt 9=LOS 10=Comp 11=BedType
    Dim dictBCEntry As Object: Set dictBCEntry = CreateObject("Scripting.Dictionary"): dictBCEntry.CompareMode = 1
    Dim dictBCGroup As Object: Set dictBCGroup = CreateObject("Scripting.Dictionary"): dictBCGroup.CompareMode = 1

    For i = 2 To lastRowF
        Dim caU As String: caU = Trim(CStr(fcData(i, FC_UHID)))
        Dim caB As String: caB = Trim(CStr(fcData(i, FC_BILLNO)))
        If caU = "" Then GoTo NextCARow
        If Not BillPassesFilter(caB) Then GoTo NextCARow
        Dim caKey As String: caKey = caU & "|" & caB

        ' Allow SP bills (Builtup) and PH bills (CV/Primary); skip PP/HMP/ED/IVF
        If dictExclude.exists(caKey) And Not dictSPBills.exists(caKey) Then GoTo NextCARow

        ' Consultations service rows only
        If Trim(UCase(CStr(fcData(i, FC_SVCNAME)))) <> SVC_CONSULTATIONS Then GoTo NextCARow
        Dim caItem As String: caItem = Trim(CStr(fcData(i, FC_ITEMNAME)))
        If InStr(1, UCase(caItem), "ON CALL") > 0 Then GoTo NextCARow
        If InStr(1, UCase(caItem), "DELIVERY ATTENDANT") > 0 Then GoTo NextCARow
        Dim caAmt As Double: caAmt = val(fcData(i, FC_NETAMT))
        If caAmt <= 0 Then GoTo NextCARow
        Dim caStripped As String: caStripped = StripNamePrefix(caItem)
        Dim caAdmDoc As String: caAdmDoc = Trim(CStr(fcData(i, FC_ADMDOC)))
        Dim caPerf As String: caPerf = Trim(CStr(fcData(i, FC_PERFDOC)))

        If dictSPBills.exists(caKey) Then
            ' ---- Builtup Consultations (SP bills) ----
            If UCase(caPerf) = "DR.RMO" Or UCase(caPerf) = "RMO" Or _
               UCase(caPerf) = "DR.CASUALTY DOCTOR" Or UCase(caPerf) = "CASUALTY DOCTOR" Then GoTo NextCARow
            Dim bcSumR As Long: bcSumR = IIf(dictSumRow.exists(caKey), CLng(dictSumRow(caKey)), 0)
            Dim bcLOS As Variant: bcLOS = ""
            Dim bcComp As String: bcComp = ""
            Dim bcBedT As String: bcBedT = ""
            If bcSumR > 0 Then
                bcLOS = val(fcData(bcSumR, FC_LOS))
                bcComp = FirstWord(CStr(fcData(bcSumR, FC_COMP)))
                bcBedT = CStr(fcData(bcSumR, FC_BEDTYPE))
            End If
            Dim bcNetAmt As Double: bcNetAmt = 0
            If dictIPNet.exists(caKey) Then bcNetAmt = val(dictIPNet(caKey))
            Dim bcDk As String: bcDk = caKey & "|" & caStripped
            If dictBCEntry.exists(bcDk) Then
                Dim bcEx As Variant: bcEx = dictBCEntry(bcDk)
                bcEx(7) = val(bcEx(7)) + caAmt
                dictBCEntry(bcDk) = bcEx
            Else
                Dim bcArr(11) As Variant
                bcArr(0) = caU: bcArr(1) = caB: bcArr(2) = fcData(i, FC_IPNO)
                bcArr(3) = fcData(i, FC_DISCHARGE): bcArr(4) = fcdata(i, FC_PATNAME)
                bcArr(5) = caStripped: bcArr(6) = caAdmDoc
                bcArr(7) = caAmt: bcArr(8) = bcNetAmt
                bcArr(9) = bcLOS: bcArr(10) = bcComp: bcArr(11) = bcBedT
                dictBCEntry(bcDk) = bcArr
                If Not dictBCGroup.exists(caStripped) Then
                    Dim newBCCol As Collection: Set newBCCol = New Collection
                    dictBCGroup.Add caStripped, newBCCol
                End If
                dictBCGroup(caStripped).Add bcDk
            End If
        Else
            ' ---- PH bills: CrossVisit or Primary ----
            Dim caNetAmt As Double: caNetAmt = 0
            Dim caLOS As Variant: caLOS = ""
            Dim caComp As String: caComp = ""
            Dim caBedT As String: caBedT = ""
            Dim caIPNo As Variant: caIPNo = fcData(i, FC_IPNO)
            Dim caDischarge As Variant: caDischarge = fcData(i, FC_DISCHARGE)
            Dim caPatName As String: caPatName = Trim(CStr(fcData(i, FC_PATNAME)))
            If phInfo.exists(caKey) Then
                Dim phBi As Variant: phBi = phInfo(caKey)
                caNetAmt = val(phBi(0)): caLOS = phBi(1)
                caComp = CStr(phBi(2)): caBedT = CStr(phBi(3))
                caIPNo = phBi(4)
                If CStr(phBi(7)) <> "" Then
                    caDischarge = phBi(6): caPatName = CStr(phBi(7))
                End If
            End If

            If UCase(caStripped) = UCase(caAdmDoc) Then
                ' Primary consult (admitting doctor row)
                If Not dictPrimEntry.exists(caKey) Then
                    Dim prArr(11) As Variant
                    prArr(0) = caU: prArr(1) = caB: prArr(2) = caIPNo
                    prArr(3) = caDischarge: prArr(4) = caPatName
                    prArr(5) = caAdmDoc: prArr(6) = caAdmDoc
                    prArr(7) = 0: prArr(8) = caNetAmt
                    prArr(9) = caLOS: prArr(10) = caComp: prArr(11) = caBedT
                    dictPrimEntry(caKey) = prArr
                    If Not dictPrimGroup.exists(caAdmDoc) Then
                        Dim newPrimCol As Collection: Set newPrimCol = New Collection
                        dictPrimGroup.Add caAdmDoc, newPrimCol
                    End If
                    dictPrimGroup(caAdmDoc).Add caKey
                End If
                Dim prBd As Variant: prBd = dictPrimEntry(caKey)
                prBd(7) = val(prBd(7)) + caAmt
                dictPrimEntry(caKey) = prBd
            Else
                ' Cross visit (different doctor)
                Dim cvDk As String: cvDk = caKey & "|" & caStripped
                If dictCVEntry.exists(cvDk) Then
                    Dim cvEx As Variant: cvEx = dictCVEntry(cvDk)
                    cvEx(7) = val(cvEx(7)) + caAmt
                    dictCVEntry(cvDk) = cvEx
                Else
                    Dim cvArr(11) As Variant
                    cvArr(0) = caU: cvArr(1) = caB: cvArr(2) = caIPNo
                    cvArr(3) = caDischarge: cvArr(4) = caPatName
                    cvArr(5) = caStripped: cvArr(6) = caAdmDoc
                    cvArr(7) = caAmt: cvArr(8) = caNetAmt
                    cvArr(9) = caLOS: cvArr(10) = caComp: cvArr(11) = caBedT
                    dictCVEntry(cvDk) = cvArr
                    If Not dictCVGroup.exists(caStripped) Then
                        Dim newCVCol As Collection: Set newCVCol = New Collection
                        dictCVGroup.Add caStripped, newCVCol
                    End If
                    dictCVGroup(caStripped).Add cvDk
                End If
            End If
        End If
NextCARow:
    Next i

    ' Write header row
    Dim writeRow As Long: writeRow = 1
    Call WriteColHeaders(wsC, writeRow, GetCurrentHeaders(SHEET_CONSULTATIONS))
    wsC.Activate: wsC.Rows(2).Select: ActiveWindow.FreezePanes = True: wsC.Cells(1, 1).Select

    Dim srNo As Long: srNo = 1
    Dim gKey As Variant, gCol As Collection, gEntry As Variant, gData As Variant
    Dim gBkt(1) As Collection, gBktI As Long

    ' ---- CrossVisits rows ----
    For Each gKey In dictCVGroup.Keys
        Set gCol = dictCVGroup(gKey)
        For gBktI = 0 To 1: Set gBkt(gBktI) = New Collection: Next gBktI
        For Each gEntry In gCol
            gData = dictCVEntry(CStr(gEntry))
            gBkt(GetHighlightBucket(CStr(gData(1)), CStr(gData(10)))).Add gEntry
        Next gEntry
        For gBktI = 0 To 1
            For Each gEntry In gBkt(gBktI)
                gData = dictCVEntry(CStr(gEntry))
                wsC.Cells(writeRow, 1).Value = srNo
                wsC.Cells(writeRow, 2).Value = gData(0): wsC.Cells(writeRow, 3).Value = gData(2)
                wsC.Cells(writeRow, 4).Value = gData(1): wsC.Cells(writeRow, 5).Value = gData(3)
                wsC.Cells(writeRow, 6).Value = gData(4)
                wsC.Cells(writeRow, 7).Value = gData(5)    ' Performing Doctor (consultant)
                wsC.Cells(writeRow, 8).Value = gData(6)    ' Admitting Doctor
                wsC.Cells(writeRow, 9).Value = Round(val(gData(7)), 0)   ' System Doc Share
                wsC.Cells(writeRow, 10).Value = Round(val(gData(7)), 0)  ' Final Payout
                wsC.Cells(writeRow, 10).Font.Italic = True
                wsC.Cells(writeRow, 11).Value = Round(val(gData(8)), 0)  ' Net Amount
                wsC.Cells(writeRow, 12).Value = gData(11)  ' BedType
                wsC.Cells(writeRow, 13).Value = gData(9)   ' LOS
                wsC.Cells(writeRow, 14).Value = gData(10)  ' Company Name
                wsC.Cells(writeRow, 15).Value = "CrossVisits"
                wsC.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                wsC.Cells(writeRow, 9).NumberFormat = "#,##0"
                wsC.Cells(writeRow, 10).NumberFormat = "#,##0"
                wsC.Cells(writeRow, 11).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsC, writeRow, CStr(gData(1)), CStr(gData(10)), 15, gData(9))
                If IsNumeric(gData(9)) Then If CDbl(gData(9)) <= 1 Then wsC.Cells(writeRow, 13).Font.Bold = True
                wsC.Cells(writeRow, 10).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: srNo = srNo + 1
            Next gEntry
        Next gBktI
    Next gKey

    ' ---- Primary rows ----
    For Each gKey In dictPrimGroup.Keys
        Set gCol = dictPrimGroup(gKey)
        For gBktI = 0 To 1: Set gBkt(gBktI) = New Collection: Next gBktI
        For Each gEntry In gCol
            gData = dictPrimEntry(CStr(gEntry))
            gBkt(GetHighlightBucket(CStr(gData(1)), CStr(gData(10)))).Add gEntry
        Next gEntry
        For gBktI = 0 To 1
            For Each gEntry In gBkt(gBktI)
                gData = dictPrimEntry(CStr(gEntry))
                wsC.Cells(writeRow, 1).Value = srNo
                wsC.Cells(writeRow, 2).Value = gData(0): wsC.Cells(writeRow, 3).Value = gData(2)
                wsC.Cells(writeRow, 4).Value = gData(1): wsC.Cells(writeRow, 5).Value = gData(3)
                wsC.Cells(writeRow, 6).Value = gData(4)
                wsC.Cells(writeRow, 7).Value = gData(5)    ' Performing Doctor (= Admitting)
                wsC.Cells(writeRow, 8).Value = gData(6)    ' Admitting Doctor
                wsC.Cells(writeRow, 9).Value = Round(val(gData(7)), 0)   ' System Doc Share (= Primary Consults)
                wsC.Cells(writeRow, 10).Value = Round(val(gData(7)), 0)  ' Final Payout
                wsC.Cells(writeRow, 10).Font.Italic = True
                wsC.Cells(writeRow, 11).Value = Round(val(gData(8)), 0)  ' Net Amount
                wsC.Cells(writeRow, 12).Value = gData(11)  ' BedType
                wsC.Cells(writeRow, 13).Value = gData(9)   ' LOS
                wsC.Cells(writeRow, 14).Value = gData(10)  ' Company Name
                wsC.Cells(writeRow, 15).Value = "Primary"
                wsC.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                wsC.Cells(writeRow, 9).NumberFormat = "#,##0"
                wsC.Cells(writeRow, 10).NumberFormat = "#,##0"
                wsC.Cells(writeRow, 11).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsC, writeRow, CStr(gData(1)), CStr(gData(10)), 15, gData(9))
                If IsNumeric(gData(9)) Then If CDbl(gData(9)) <= 1 Then wsC.Cells(writeRow, 13).Font.Bold = True
                wsC.Cells(writeRow, 10).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: srNo = srNo + 1
            Next gEntry
        Next gBktI
    Next gKey

    ' ---- Builtup rows ----
    For Each gKey In dictBCGroup.Keys
        Set gCol = dictBCGroup(gKey)
        For gBktI = 0 To 1: Set gBkt(gBktI) = New Collection: Next gBktI
        For Each gEntry In gCol
            gData = dictBCEntry(CStr(gEntry))
            gBkt(GetHighlightBucket(CStr(gData(1)), CStr(gData(10)))).Add gEntry
        Next gEntry
        For gBktI = 0 To 1
            For Each gEntry In gBkt(gBktI)
                gData = dictBCEntry(CStr(gEntry))
                wsC.Cells(writeRow, 1).Value = srNo
                wsC.Cells(writeRow, 2).Value = gData(0): wsC.Cells(writeRow, 3).Value = gData(2)
                wsC.Cells(writeRow, 4).Value = gData(1): wsC.Cells(writeRow, 5).Value = gData(3)
                wsC.Cells(writeRow, 6).Value = gData(4)
                wsC.Cells(writeRow, 7).Value = gData(5)    ' Performing Doctor
                wsC.Cells(writeRow, 8).Value = gData(6)    ' Admitting Doctor
                wsC.Cells(writeRow, 9).Value = Round(val(gData(7)), 0)   ' System Doc Share
                wsC.Cells(writeRow, 10).Value = Round(val(gData(7)), 0)  ' Final Payout
                wsC.Cells(writeRow, 10).Font.Italic = True
                wsC.Cells(writeRow, 11).Value = Round(val(gData(8)), 0)  ' Net Amount
                wsC.Cells(writeRow, 12).Value = gData(11)  ' BedType
                wsC.Cells(writeRow, 13).Value = gData(9)   ' LOS
                wsC.Cells(writeRow, 14).Value = gData(10)  ' Company Name
                wsC.Cells(writeRow, 15).Value = "Builtup"
                wsC.Cells(writeRow, 5).NumberFormat = "dd-mmm-yyyy"
                wsC.Cells(writeRow, 9).NumberFormat = "#,##0"
                wsC.Cells(writeRow, 10).NumberFormat = "#,##0"
                wsC.Cells(writeRow, 11).NumberFormat = "#,##0"
                Call ApplySPRowHighlight(wsC, writeRow, CStr(gData(1)), CStr(gData(10)), 15, gData(9))
                If IsNumeric(gData(9)) Then If CDbl(gData(9)) <= 1 Then wsC.Cells(writeRow, 13).Font.Bold = True
                wsC.Cells(writeRow, 10).Interior.ColorIndex = xlColorIndexNone
                writeRow = writeRow + 1: srNo = srNo + 1
            Next gEntry
        Next gBktI
    Next gKey

    If writeRow <= 2 Then
        Application.DisplayAlerts = False
        wsC.Delete
        Application.DisplayAlerts = True
        GoTo ConsAllCleanup
    End If

    Call ApplyBorders(wsC, 3, writeRow - 1, 15)
    Call ApplyThickOutsideBorder(wsC, 1, writeRow - 1, 9, 10)
    Call ApplyStdColWidths(wsC, 15, 9)
    wsC.Cells(1, 1).Select: wsC.Activate

ConsAllCleanup:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True
End Sub
