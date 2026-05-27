Attribute VB_Name = "HospitalRules"
Option Explicit

' =====================================================
' HOSPITALRULES.BAS
'
' Central repository for ALL per-hospital configuration:
' payout percentages, sheet headers, and tab colours.
'
' HOW TO CHANGE A RULE:
'   Open this file → find the hospital's Case branch → edit.
'   No other file needs touching.
'
' HOW TO ADD A NEW HOSPITAL:
'   1. Add SYS_* constant to RulesConfig.bas
'   2. Add prefix detection to HospitalConfig.DetectHospitalSystemFromBillNo
'   3. Add Case SYS_* branches in GetPayoutRules and GetSheetTabColor
'   4. Add hospital-specific header overrides inside each Hdr* function
' =====================================================


' =====================================================
' SECTION 1 — PAYOUT RULES
' Returns a Dictionary keyed by rule name.
' Use the convenience wrappers in HospitalConfig in all
' production code (GetCurrentConsultDocPct, etc.) — never
' call this function directly from sheet builders.
' =====================================================

Public Function GetPayoutRules(ByVal hospitalSystem As String) As Object
    Dim rules As Object
    Set rules = CreateObject("Scripting.Dictionary")
    rules.CompareMode = 1

    Select Case UCase(Trim(hospitalSystem))

        Case UCase(SYS_BORSE)
            rules("CONSULT_DOC_PCT") = 0.7
            rules("CONSULT_SVH_PCT") = 0.3
            rules("IVF_PRIMARY_PCT") = 0.1
            rules("IVF_ASST_PCT")    = 0.1
            rules("PHYSICIAN_PCT")   = 0.15

        Case UCase(SYS_AUNDH)
            rules("CONSULT_DOC_PCT") = 0.7    ' TODO: confirm Aundh rate
            rules("CONSULT_SVH_PCT") = 0.3
            rules("IVF_PRIMARY_PCT") = 0.1    ' TODO: confirm Aundh rate
            rules("IVF_ASST_PCT")    = 0.1
            rules("PHYSICIAN_PCT")   = 0.15   ' TODO: confirm Aundh rate

        Case UCase(SYS_WAKAD)
            rules("CONSULT_DOC_PCT") = 0.7    ' TODO: confirm Wakad rate
            rules("CONSULT_SVH_PCT") = 0.3
            rules("IVF_PRIMARY_PCT") = 0.1    ' TODO: confirm Wakad rate
            rules("IVF_ASST_PCT")    = 0.1
            rules("PHYSICIAN_PCT")   = 0.15   ' TODO: confirm Wakad rate

        Case Else
            ' Fallback to RulesConfig constants when hospital unknown
            rules("CONSULT_DOC_PCT") = RULE_CONSULT_DOC_PCT
            rules("CONSULT_SVH_PCT") = RULE_CONSULT_SVH_PCT
            rules("IVF_PRIMARY_PCT") = RULE_IVF_PRIMARY_PCT
            rules("IVF_ASST_PCT")    = RULE_IVF_ASST_PCT
            rules("PHYSICIAN_PCT")   = RULE_PHYSICIAN_PCT

    End Select

    Set GetPayoutRules = rules
End Function


' =====================================================
' SECTION 2 — SHEET HEADERS
' Returns the header Array for a given hospital + sheet.
' Use GetCurrentHeaders(SHEET_*) in sheet builders.
' =====================================================

Public Function GetSheetHeaders(ByVal hospitalSystem As String, ByVal sheetType As String) As Variant
    Dim sys   As String: sys   = UCase(Trim(hospitalSystem))
    Dim sType As String: sType = UCase(Trim(sheetType))

    Select Case sType
        Case UCase(SHEET_BLDUP_SURGEONS):   GetSheetHeaders = HdrBuiltupSurgeons(sys)
        Case UCase(SHEET_BLDUP_ASST):       GetSheetHeaders = HdrBuiltupAsst(sys)
        Case UCase(SHEET_BLDUP_CONSULT):    GetSheetHeaders = HdrBuiltupConsult(sys)
        Case UCase(SHEET_BLDUP_PROC):       GetSheetHeaders = HdrBuiltupProc(sys)
        Case UCase(SHEET_BLDUP_ANA):        GetSheetHeaders = HdrBuiltupAna(sys)
        Case UCase(SHEET_PKG_SURGEONS):     GetSheetHeaders = HdrPkgSurgeons(sys)
        Case UCase(SHEET_PKG_MTP):          GetSheetHeaders = HdrPkgMTP(sys)
        Case UCase(SHEET_PKG_PROC):         GetSheetHeaders = HdrPkgProc(sys)
        Case UCase(SHEET_PHYS_PRIMARY):     GetSheetHeaders = HdrPhysPrimary(sys)
        Case UCase(SHEET_PHYS_CROSSVISITS): GetSheetHeaders = HdrPhysCrossVisits(sys)
        Case UCase(SHEET_PHYS_PROC):        GetSheetHeaders = HdrPhysProc(sys)
        Case UCase(SHEET_CASUALTY):         GetSheetHeaders = HdrCasualty(sys)
        Case UCase(SHEET_IVF):              GetSheetHeaders = HdrIVF(sys)
        Case UCase(SHEET_IPD_RADIO), UCase(SHEET_2D_ECHO): GetSheetHeaders = HdrIPDRadio(sys)
        Case UCase(SHEET_LACTATION):        GetSheetHeaders = HdrLactation(sys)
        Case UCase(SHEET_EQUIPMENT):        GetSheetHeaders = HdrEquipment(sys)
        Case UCase(SHEET_DAILY_VISIT):      GetSheetHeaders = HdrDailyVisit(sys)
        Case UCase(SHEET_CONSULTATIONS):    GetSheetHeaders = HdrConsultations(sys)
        Case "SINGLESHEET":                 GetSheetHeaders = HdrSingleSheet(sys)
        Case Else:                          GetSheetHeaders = Array()
    End Select
End Function


' =====================================================
' SECTION 2B — SHEET APPLICABILITY
' Returns False when a sheet type should be skipped for
' the given hospital (e.g. Borse has no IVF or Lactation).
' =====================================================

Public Function IsSheetApplicable(ByVal hospitalSystem As String, ByVal sheetType As String) As Boolean
    Dim sys   As String: sys   = UCase(Trim(hospitalSystem))
    Dim sType As String: sType = UCase(Trim(sheetType))

    Select Case sys
        Case UCase(SYS_BORSE)
            Select Case sType
                Case UCase(SHEET_IVF), UCase(SHEET_LACTATION), UCase(SHEET_EQUIPMENT), _
                     UCase(SHEET_DAILY_VISIT), UCase(SHEET_CONSULTATIONS)
                    IsSheetApplicable = False: Exit Function
            End Select
        Case UCase(SYS_AUNDH)
            Select Case sType
                Case UCase(SHEET_IVF), UCase(SHEET_LACTATION)
                    IsSheetApplicable = False: Exit Function
            End Select
        Case UCase(SYS_WAKAD)
            Select Case sType
                Case UCase(SHEET_EQUIPMENT), UCase(SHEET_DAILY_VISIT), UCase(SHEET_CONSULTATIONS)
                    IsSheetApplicable = False: Exit Function
            End Select
    End Select
    IsSheetApplicable = True
End Function


' =====================================================
' SECTION 3 — TAB COLOURS
' Colour scheme is per-hospital within each sheet group.
' Builtup group:    Borse=blue   Aundh=green  Wakad=yellow
' Package group:    Borse=yellow Aundh=green  Wakad=blue
' Physician group:  Borse=green  Aundh=blue   Wakad=yellow
' Specialty group:  Borse=blue   Aundh=green  Wakad=yellow
' =====================================================

Public Function GetSheetTabColor(ByVal hospitalSystem As String, ByVal sheetType As String) As Long
    Dim sys   As String: sys   = UCase(Trim(hospitalSystem))
    Dim sType As String: sType = UCase(Trim(sheetType))

    Select Case sType

        ' IPD Radio group — shared colour across all three sheets
        Case UCase(SHEET_IPD_RADIO), UCase(SHEET_2D_ECHO), UCase(SHEET_EQUIPMENT)
            GetSheetTabColor = RGB(135, 195, 235)  ' steel blue

        Case UCase(SHEET_BLDUP_SURGEONS), UCase(SHEET_BLDUP_ASST), _
             UCase(SHEET_BLDUP_PROC), UCase(SHEET_BLDUP_ANA)
            Select Case sys
                Case UCase(SYS_BORSE): GetSheetTabColor = RGB(173, 216, 230)  ' light blue
                Case UCase(SYS_AUNDH): GetSheetTabColor = RGB(144, 238, 144)  ' light green
                Case UCase(SYS_WAKAD): GetSheetTabColor = RGB(255, 255, 153)  ' light yellow
                Case Else:             GetSheetTabColor = RGB(173, 216, 230)
            End Select

        Case UCase(SHEET_PKG_SURGEONS), UCase(SHEET_PKG_MTP), UCase(SHEET_PKG_PROC)
            Select Case sys
                Case UCase(SYS_BORSE): GetSheetTabColor = RGB(255, 255, 153)  ' light yellow
                Case UCase(SYS_AUNDH): GetSheetTabColor = RGB(144, 238, 144)  ' light green
                Case UCase(SYS_WAKAD): GetSheetTabColor = RGB(173, 216, 230)  ' light blue
                Case Else:             GetSheetTabColor = RGB(255, 255, 153)
            End Select

        ' Consultation group: Phys.CrossVisits, Phys.Primary, Builtup Consultations, Consultations
        ' Aundh: light orange (distinct from all other groups); Borse/Wakad: keep prior scheme
        Case UCase(SHEET_PHYS_PRIMARY), UCase(SHEET_PHYS_CROSSVISITS), _
             UCase(SHEET_BLDUP_CONSULT), UCase(SHEET_CONSULTATIONS)
            Select Case sys
                Case UCase(SYS_BORSE): GetSheetTabColor = RGB(144, 238, 144)  ' light green
                Case UCase(SYS_AUNDH): GetSheetTabColor = RGB(255, 192, 128)  ' light orange
                Case UCase(SYS_WAKAD): GetSheetTabColor = RGB(255, 255, 153)  ' light yellow
                Case Else:             GetSheetTabColor = RGB(255, 192, 128)
            End Select

        Case UCase(SHEET_PHYS_PROC)
            Select Case sys
                Case UCase(SYS_BORSE): GetSheetTabColor = RGB(144, 238, 144)  ' light green
                Case UCase(SYS_AUNDH): GetSheetTabColor = RGB(173, 216, 230)  ' light blue
                Case UCase(SYS_WAKAD): GetSheetTabColor = RGB(255, 255, 153)  ' light yellow
                Case Else:             GetSheetTabColor = RGB(144, 238, 144)
            End Select

        Case Else
            ' Specialty group (Casualty, IVF, IPD Radio, Lactation) and anything else
            Select Case sys
                Case UCase(SYS_BORSE): GetSheetTabColor = RGB(173, 216, 230)  ' light blue
                Case UCase(SYS_AUNDH): GetSheetTabColor = RGB(144, 238, 144)  ' light green
                Case UCase(SYS_WAKAD): GetSheetTabColor = RGB(255, 255, 153)  ' light yellow
                Case Else:             GetSheetTabColor = RGB(255, 255, 255)  ' white
            End Select

    End Select
End Function


' =====================================================
' PRIVATE HEADER BUILDERS
' One function per sheet type.
' To add a hospital-specific column variant: add a
' Select Case on sys inside the relevant function and
' return a different array for that hospital.
' =====================================================

Private Function HdrBuiltupSurgeons(ByVal sys As String) As Variant
    Dim h As Variant
    If sys = UCase(SYS_BORSE) Then
        ' Borse: cols L/M/N (Referral Doc, 10% Affiliation, Final Payout) removed;
        ' col K renamed "Final Payout" instead of "Final Doc Share" (35 cols total)
        h = Array( _
            "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
            "Performing Doctor", "Admitting Doctor", "Surgery Name", _
            "System Doc Share", "Final Payout", _
            "Net Amount", "Discount", "Gross Amount", "BedType", "Surgery Level", "LOS", "Company Name", "", _
            "Asst. Doc Share", "Anaesthetist Share", _
            "Consultations", "Radiology Services", "Laboratory Services", SVC_PHARMACY, _
            "Procedure Charges", "All Else", "OTCharges Net", _
            "Case Type", "Doc Speciality", "Discharge Bed", "Discharge Ward", _
            "Bill Type", "Individual Due", "Company Due")
    Else
        h = Array( _
            "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
            "Performing Doctor", "Admitting Doctor", "Surgery Name", _
            "System Doc Share", "Final Doc Share", "Referral Doc", "10% Affiliation", "Final Payout", _
            "Net Amount", "Discount", "Gross Amount", "BedType", "Surgery Level", "LOS", "Company Name", "", _
            "Asst. Doc Share", "Anaesthetist Share", _
            "Consultations", "Radiology Services", "Laboratory Services", SVC_PHARMACY, _
            "Procedure Charges", "All Else", "OTCharges Net", _
            "Case Type", "Doc Speciality", "Discharge Bed", "Discharge Ward", _
            "Bill Type", "Individual Due", "Company Due")
    End If
    HdrBuiltupSurgeons = h
End Function

Private Function HdrBuiltupAsst(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Asst. Doctor Name", "Admitting Doctor", "Surgery Name", _
        "System Doc Share", "Final Payout", _
        "Net Amount", "Discount", "Gross Amount", "BedType", "Surgery Level", "LOS", "Company Name", "")
    HdrBuiltupAsst = h
End Function

Private Function HdrBuiltupConsult(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Surgeon Doctor", "Admitting Doctor", "Surgery Name", _
        "System Doc Share", "Final Payout", _
        "Net Amount", "Discount", "Gross Amount", "BedType", "Surgery Level", "LOS", "Company Name", "")
    HdrBuiltupConsult = h
End Function

Private Function HdrBuiltupProc(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "Procedure", _
        "System Doc Share", "Final Payout", _
        "Net Amount", "Discount", "Gross Amount", "BedType", "Surgery Level", "LOS", "Company Name", "")
    HdrBuiltupProc = h
End Function

Private Function HdrBuiltupAna(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "Surgery Name", _
        "System Doc Share", "Final Payout", _
        "Net Amount", "Discount", "Gross Amount", "BedType", "Surgery Level", "LOS", "Company Name", "")
    HdrBuiltupAna = h
End Function

Private Function HdrPkgSurgeons(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Doctor Name", "Admitting Doctor", "Surgery Name", "System Doc Share", "Final Payout", _
        "Surgery Package Amt", "Net Amount", "BedType", "Surgery Level", "LOS", "Company Name", "", _
        "Asst. Doc Share", "Anaesthetist Share", _
        "Consultations", "Radiology Services", "Laboratory Services", SVC_PHARMACY, _
        "Procedure Charges", "All Else", _
        "Case Type", "Doc Speciality", "Discharge Bed", "Discharge Ward", _
        "Bill Type", "Individual Due", "Company Due")
    HdrPkgSurgeons = h
End Function

Private Function HdrPkgMTP(ByVal sys As String) As Variant
    ' Same layout as PkgSurgeons but col 7 is "Performing Doctor" not "Doctor Name"
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "Surgery Name", "System Doc Share", "Final Payout", _
        "Surgery Package Amt", "Net Amount", "BedType", "Surgery Level", "LOS", "Company Name", "", _
        "Asst. Doc Share", "Anaesthetist Share", _
        "Consultations", "Radiology Services", "Laboratory Services", SVC_PHARMACY, _
        "Procedure Charges", "All Else", _
        "Case Type", "Doc Speciality", "Discharge Bed", "Discharge Ward", _
        "Bill Type", "Individual Due", "Company Due")
    HdrPkgMTP = h
End Function

Private Function HdrPkgProc(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "Procedure", _
        "System Doc Share", "Final Payout", "Net Amount", _
        "BedType", "Surgery Level", "LOS", "Company Name", "")
    HdrPkgProc = h
End Function

Private Function HdrPhysPrimary(ByVal sys As String) As Variant
    Dim h As Variant
    If sys = UCase(SYS_BORSE) Then
        h = Array( _
            "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
            "Performing Doctor", "Admitting Doctor", _
            "Primary Consults", "On Call Ped.", "Cross Visits", _
            "Radiology", "Laboratory", "Pharmacy", "Procedures", "Vita-Proc", _
            "Admin Charges", _
            "Net Amount", "Shareable Net Amount", "System Doc Share", "Final Payout", _
            "Doc Speciality", "BedType", "LOS", "Company Name")
    Else
        h = Array( _
            "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
            "Performing Doctor", "Admitting Doctor", _
            "Primary Consults", "On Call Ped.", "Cross Visits", _
            "Radiology", "Laboratory", "Pharmacy", "Procedures", _
            "Net Amount", "Shareable Net Amount", "System Doc Share", "Final Doc Share", _
            "Basic Crosscheck", "Referral Status", "Final Payout", _
            "BedType", "LOS", "Company Name")
    End If
    HdrPhysPrimary = h
End Function

Private Function HdrPhysCrossVisits(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "System Doc Share", _
        "Final Payout", "BedType", "LOS", "Company Name", "Section")
    HdrPhysCrossVisits = h
End Function

Private Function HdrPhysProc(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "Procedure", "Procedure Charges", _
        "Final Payout", "BedType", "LOS", "Company Name")
    HdrPhysProc = h
End Function

Private Function HdrCasualty(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "Surgery Name", "System Doc Share", "Final Payout", _
        "Net Amount", "BedType", "Services", "LOS", "Company Name")
    HdrCasualty = h
End Function

Private Function HdrIVF(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Doctor Name", "Surgery Name", "Net Amount", "BedType", _
        "System Pri.Doc Share", "Final Pri.Doc Share", _
        "System Asst.Doc Share", "Final Asst.Doc Share")
    HdrIVF = h
End Function

Private Function HdrIPDRadio(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "Procedure", _
        "System Doc Share", "Final Payout", "Net Amount", _
        "BedType", "LOS", "Company Name", "Section")
    HdrIPDRadio = h
End Function

Private Function HdrLactation(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "Procedure", "Final Payout")
    HdrLactation = h
End Function

Private Function HdrSingleSheet(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "Surgery Name", _
        "Type", "Final Doc Share", "Net Amount")
    HdrSingleSheet = h
End Function

Private Function HdrDailyVisit(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "ItemName", _
        "System Doc Share", "SVH Aundh", "Dr Adkar", "Dr Mangesh", _
        "Net Amount", "BedType", "LOS", "Company Name")
    HdrDailyVisit = h
End Function

Private Function HdrEquipment(ByVal sys As String) As Variant
    Dim h As Variant
    h = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", "ItemName", _
        "System Doc Share", "Final Payout", "Net Amount", _
        "BedType", "LOS", "Company Name")
    HdrEquipment = h
End Function

Private Function HdrConsultations(ByVal sys As String) As Variant
    HdrConsultations = Array( _
        "Sr.No", "UHID", "IPNo", "Bill No", "Discharge Date", "Patient Name", _
        "Performing Doctor", "Admitting Doctor", _
        "System Doc Share", "Final Payout", "Net Amount", _
        "BedType", "LOS", "Company Name", "Type")
End Function
