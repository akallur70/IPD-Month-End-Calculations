Attribute VB_Name = "RulesConfig"
Option Explicit

' =====================================================
' RULESCONFIG.BAS
'
' Single source of truth for all business rules.
'
' HOW TO USE:
'   To change a percentage, threshold, service name,
'   or classification rule -> edit ONLY this file.
'   Never change CoreProcessing, SharedUtils, or
'   PayoutsAndUI for rule-only adjustments.
'
' No sheet interaction. No dependencies on other modules.
' =====================================================


' =====================================================
' SECTION 1 - PAYOUT PERCENTAGE RULES
' =====================================================

' --- Consultation split ---
' Of total consultation revenue for a bill:
'   RULE_CONSULT_DOC_PCT  goes to the performing doctor
'   RULE_CONSULT_SVH_PCT  goes to the hospital
' Both must sum to 1.0
Public Const RULE_CONSULT_DOC_PCT   As Double = 0.7    ' 70% to performing doctor
Public Const RULE_CONSULT_SVH_PCT   As Double = 0.3    ' 30% to hospital (SVH share)

' --- IVF payout shares ---
' Applied to Net Amount of each IVF bill
Public Const RULE_IVF_PRIMARY_PCT   As Double = 0.1    ' 10% to primary doctor
Public Const RULE_IVF_ASST_PCT      As Double = 0.1    ' 10% to assistant doctor

' --- Physician payout ---
' Applied to Shareable Net Amount
' Shareable Net = Net Amount - Cross Visits - Pharmacy - Procedures
Public Const RULE_PHYSICIAN_PCT     As Double = 0.15   ' 15% payout on shareable net


' =====================================================
' SECTION 2 - HIGHLIGHT / COLOUR THRESHOLD RULES
' =====================================================

' LOS <= this value triggers the yellow (day-care) highlight
Public Const RULE_LOS_THRESHOLD     As Long = 1


' =====================================================
' SECTION 3 - COLOURS
' All RGB values stored as Long constants.
' Use CLR_* names throughout all modules;
' never use raw RGB() calls in processing code.
' =====================================================

' FinalClean / payout sheet structural colours
Public Const CLR_SUMMARY    As Long = 10079487  ' RGB(255,204,153) orange  - summary rows
Public Const CLR_ANLY_HDR   As Long = 14408669  ' RGB(221,235,247) blue    - analytics col headers
Public Const CLR_ROW_HDR    As Long = 16763546  ' RGB(255,230,153) yellow  - column header rows
Public Const CLR_SEC_HDR    As Long = 4483652   ' RGB(68,114,196)  blue    - section header rows
Public Const CLR_GRID       As Long = 13158600  ' RGB(200,200,200) grey    - border lines

' Payout row highlight colours
Public Const CLR_LOS        As Long = 12907519  ' RGB(255,243,196) yellow  - LOS <= threshold
Public Const CLR_CORP       As Long = 16443606  ' RGB(214,232,250) blue    - corporate payer
Public Const CLR_BOTH       As Long = 16243176  ' RGB(232,217,247) purple  - LOS<=threshold + Corp


' =====================================================
' SECTION 4 - SERVICE NAME STRINGS
' All ServiceName values used in Select Case / If blocks.
' Always compare against UCase(Trim(...)) of the cell.
' =====================================================

Public Const SVC_CONSULTATIONS      As String = "CONSULTATIONS"
Public Const SVC_SURGEONFEE         As String = "SURGEONFEE NET"
Public Const SVC_ANESTHESIA         As String = "ANESTHESIA NET"
Public Const SVC_ANAESTHETIST_FEE   As String = "ANAESTHETIST FEE"   ' legacy alternate spelling
Public Const SVC_ANAESTHESIST_FEE  As String = "ANAESTHESIST FEE"   ' legacy alternate spelling (extra s)
Public Const SVC_OTCHARGES          As String = "OTCHARGES NET"
Public Const SVC_ASST_SURGEON       As String = "ASST SURGEON CHARGES NET"
Public Const SVC_SURGERY_PACKAGE    As String = "SURGERY PACKAGE"
Public Const SVC_SURGEON_FEES       As String = "SURGEON FEES"       ' legacy alternate spelling (no s on Surgeon)
Public Const SVC_SURGEONS_FEE      As String = "SURGEONS FEE"       ' legacy alternate spelling (s on Surgeon, no s on Fee)
Public Const SVC_PHARMACY           As String = "PHARMACY"
Public Const SVC_OTHER_CHARGES      As String = "OTHER CHARGES"
Public Const SVC_ROOM_RENT          As String = "ROOM RENT"
Public Const SVC_PROCEDURE_CHARGES  As String = "PROCEDURE CHARGES"
Public Const SVC_RADIOLOGY          As String = "RADIOLOGY SERVICES"
Public Const SVC_LABORATORY         As String = "LABORATORY SERVICES"


' =====================================================
' SECTION 5 - ITEM NAME STRINGS
' ItemName values used for sub-classification logic.
' =====================================================

Public Const ITEM_PHARMACY_CHARGES  As String = "PHARMACY CHARGES"   ' alias under OTHER CHARGES
Public Const ITEM_PHARMACY          As String = "PHARMACY"            ' alias under OTHER CHARGES
Public Const ITEM_IMPLANT_CHARGES   As String = "IMPLANT CHARGES"
Public Const ITEM_ADMIN_CHARGES     As String = "ADMIN CHARGES"       ' Borse: administrative charge line
Public Const ITEM_MTP               As String = "MTP"
Public Const ITEM_HOSPITAL_PKG      As String = "HOSPITAL PACKAGE"


' =====================================================
' SECTION 6 - SUBDEPARTMENT / BILLING FLAGS
' =====================================================

Public Const SUBDEPT_IVF            As String = "IVF"
Public Const SUBDEPT_ADMINISTRATION As String = "ADMINISTRATION"

' BillNo prefix that identifies Emergency / Casualty bills
Public Const BILLNO_ED_PREFIX       As String = "EWDI"   ' first 4 chars of BillNo


' =====================================================
' SECTION 7 - BILL CLASSIFICATION CODES
' Returned by ClassifyAllBills in SharedUtils.
' Priority order: IVF > ED > PP > SP > HMP > PH
' Do not reorder without also updating ClassifyAllBills.
' =====================================================

Public Const BCLASS_IVF             As String = "IVF"   ' IVF bills  (highest priority)
Public Const BCLASS_ED              As String = "ED"    ' Emergency / Casualty
Public Const BCLASS_PP              As String = "PP"    ' Package Payouts (Surgery Package)
Public Const BCLASS_SP              As String = "SP"    ' Surgeon Payouts (SurgeonFee Net)
Public Const BCLASS_HMP             As String = "HMP"   ' Hospital Package & MTP
Public Const BCLASS_PH              As String = "PH"    ' Physician Payouts (all else)

' Sheet names that each classification routes to
Public Const SHEET_SURGEON          As String = "Surgeon Payouts"
Public Const SHEET_BLDUP_SURGEONS   As String = "Builtup Surgeons"
Public Const SHEET_BLDUP_ASST       As String = "Builtup Asst. Surgeons"
Public Const SHEET_BLDUP_CONSULT    As String = "Builtup Consultations"
Public Const SHEET_BLDUP_PROC       As String = "Builtup Procedures"
Public Const SHEET_BLDUP_ANA        As String = "Builtup Anaesthetists"
Public Const SHEET_PKG_SURGEONS     As String = "Pkg Surgeons"
Public Const SHEET_PKG_MTP          As String = "Pkg MTP"
Public Const SHEET_PKG_PROC         As String = "Pkg Procedures"
Public Const SHEET_PHYS_PRIMARY     As String = "Phys.Primary"
Public Const SHEET_PHYS_CROSSVISITS As String = "Phys.CrossVisits"
Public Const SHEET_PHYS_PROC        As String = "Phys.Procedures"
Public Const SHEET_PACKAGE          As String = "Package Payouts"
Public Const SHEET_CASUALTY         As String = "Casualty"
Public Const SHEET_IVF              As String = "IVF"
Public Const SHEET_PHYSICIAN        As String = "Physician Payouts"
Public Const SHEET_FINALCLEAN       As String = "FinalClean"
Public Const SHEET_IPD_RADIO        As String = "IPD Radio"
Public Const SHEET_2D_ECHO          As String = "2D Echo"
Public Const SHEET_LACTATION        As String = "Lactation"
Public Const SHEET_EQUIPMENT        As String = "Equipment"
Public Const SHEET_DAILY_VISIT      As String = "Builtup Daily"
Public Const SHEET_CONSULTATIONS    As String = "Consultations"

' =====================================================
' SECTION 9 - HOSPITAL SYSTEM IDENTIFIERS
' =====================================================
Public Const SYS_BORSE             As String = "Borse"
Public Const SYS_AUNDH             As String = "Aundh"
Public Const SYS_WAKAD             As String = "Wakad"

Public Function GetHospitalBillNoPrefixes(ByVal systemName As String) As Variant
    Select Case UCase(Trim(systemName))
        Case UCase(SYS_BORSE)
            GetHospitalBillNoPrefixes = Array("IB", "EB")
        Case UCase(SYS_AUNDH)
            GetHospitalBillNoPrefixes = Array("IP", "EP")
        Case UCase(SYS_WAKAD)
            GetHospitalBillNoPrefixes = Array("IW", "EW")
        Case Else
            GetHospitalBillNoPrefixes = Array()
    End Select
End Function


' =====================================================
' SECTION 10 - ALLELSE SERVICE LIST
' Services that contribute to the "All Else" bucket
' in ComputeBillAmounts (SharedUtils).
' Add new service names here; the function reads this list.
' =====================================================

Public Function GetAllElseServices() As Variant
    GetAllElseServices = Array( _
        "BED CHARGES", _
        "DENTAL", _
        "DOCTOR VISIT CHARGES", _
        "EQUIPMENT CHARGES", _
        "GST ON PACKAGE ROOM RENT", _
        "HOSPITAL BASIC CHARGES", _
        "INSTRUMENT/EQUIPMENT", _
        "OTHER CHARGES", _
        "OTHER DAY DISCOUNT", _
        "ROOM RENT")
End Function


' =====================================================
' SECTION 9 - SURGICAL CASE TYPE DETECTION
' Service names that flag a bill as "Surgical" case type
' in Module3_FinalCleanAnalytics (CoreProcessing).
' =====================================================

Public Function GetSurgicalServiceNames() As Variant
    GetSurgicalServiceNames = Array( _
        "SurgeonFee Net", _
        "Surgeon Fees", _
        "Surgery Package")
End Function
