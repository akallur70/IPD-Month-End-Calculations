Attribute VB_Name = "HospitalConfig"
Option Explicit

Public gCurrentHospitalSystem As String
Public gCurrentHospitalRules  As Object   ' Loaded by SetCurrentHospitalSystem

' =====================================================
' GETTERS / SETTERS FOR CURRENT HOSPITAL SYSTEM
' =====================================================

Public Function GetCurrentHospitalSystem() As String
    If gCurrentHospitalSystem = "" Then Call TryAutoDetectHospitalSystem
    GetCurrentHospitalSystem = gCurrentHospitalSystem
End Function

Private Sub TryAutoDetectHospitalSystem()
    Dim sheets As Variant: sheets = Array("Custom", "Breakup", "IP Bill", "DSD")
    Dim i As Long
    For i = 0 To 3
        Dim sysName As String: sysName = GetSystemFromUploadSheet(CStr(sheets(i)))
        If sysName <> "" Then
            SetCurrentHospitalSystem sysName
            Exit Sub
        End If
    Next i
End Sub

Public Sub SetCurrentHospitalSystem(ByVal systemName As String)
    gCurrentHospitalSystem = Trim(systemName)
    Set gCurrentHospitalRules = GetPayoutRules(gCurrentHospitalSystem)
End Sub

' =====================================================
' PAYOUT RULE CONVENIENCE GETTERS
' Use these in sheet builders and SharedUtils instead of
' the RULE_* constants from RulesConfig.
' =====================================================

Public Function GetCurrentConsultDocPct() As Double
    EnsureRules
    GetCurrentConsultDocPct = CDbl(gCurrentHospitalRules("CONSULT_DOC_PCT"))
End Function

Public Function GetCurrentConsultSvhPct() As Double
    EnsureRules
    GetCurrentConsultSvhPct = CDbl(gCurrentHospitalRules("CONSULT_SVH_PCT"))
End Function

Public Function GetCurrentIvfPrimaryPct() As Double
    EnsureRules
    GetCurrentIvfPrimaryPct = CDbl(gCurrentHospitalRules("IVF_PRIMARY_PCT"))
End Function

Public Function GetCurrentIvfAsstPct() As Double
    EnsureRules
    GetCurrentIvfAsstPct = CDbl(gCurrentHospitalRules("IVF_ASST_PCT"))
End Function

Public Function GetCurrentPhysicianPct() As Double
    EnsureRules
    GetCurrentPhysicianPct = CDbl(gCurrentHospitalRules("PHYSICIAN_PCT"))
End Function

' =====================================================
' SHEET CONFIG CONVENIENCE GETTERS
' Use these in sheet builders instead of per-module
' GetXxxHeaders / GetXxxTabColor functions.
' =====================================================

Public Function GetCurrentHeaders(ByVal sheetType As String) As Variant
    GetCurrentHeaders = GetSheetHeaders(gCurrentHospitalSystem, sheetType)
End Function

Public Function GetCurrentTabColor(ByVal sheetType As String) As Long
    GetCurrentTabColor = GetSheetTabColor(gCurrentHospitalSystem, sheetType)
End Function

' =====================================================
' HOSPITAL SYSTEM DETECTION
' =====================================================

Public Function DetectHospitalSystemFromBillNo(ByVal billNo As String) As String
    Dim prefix As String
    prefix = UCase(Left(Trim(billNo), 2))
    Select Case prefix
        Case "IB", "EB"
            DetectHospitalSystemFromBillNo = SYS_BORSE
        Case "IP", "EP"
            DetectHospitalSystemFromBillNo = SYS_AUNDH
        Case "IW", "EW"
            DetectHospitalSystemFromBillNo = SYS_WAKAD
        Case Else
            DetectHospitalSystemFromBillNo = ""
    End Select
End Function

Public Function GetBillNoFromUploadSheet(ByVal sheetName As String) As String
    On Error GoTo ExitHandler
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets(sheetName)
    Select Case sheetName
        Case "Custom"
            GetBillNoFromUploadSheet = CStr(ws.Cells(2, "E").Value)
        Case "Breakup"
            GetBillNoFromUploadSheet = CStr(ws.Cells(2, "B").Value)
        Case "IP Bill"
            GetBillNoFromUploadSheet = CStr(ws.Cells(2, "D").Value)
        Case "DSD"
            GetBillNoFromUploadSheet = CStr(ws.Cells(2, "S").Value)
        Case Else
            GetBillNoFromUploadSheet = ""
    End Select
    Exit Function

ExitHandler:
    GetBillNoFromUploadSheet = ""
End Function

Public Function GetSystemFromUploadSheet(ByVal sheetName As String) As String
    Dim billNo As String
    billNo = GetBillNoFromUploadSheet(sheetName)
    If billNo = "" Then
        GetSystemFromUploadSheet = ""
    Else
        GetSystemFromUploadSheet = DetectHospitalSystemFromBillNo(billNo)
    End If
End Function

Public Function AssertUploadSheetsSameHospital() As Boolean
    Dim sheetNames As Variant
    sheetNames = Array("Custom", "Breakup", "IP Bill", "DSD")

    Dim expectedSystem As String
    expectedSystem = ""

    Dim i As Long
    For i = LBound(sheetNames) To UBound(sheetNames)
        Dim sheetName As String
        sheetName = sheetNames(i)
        If Not SheetExists(sheetName) Then
            MsgBox "Required sheet [" & sheetName & "] is missing after upload.", vbCritical, "Hospital System Validation"
            AssertUploadSheetsSameHospital = False
            Exit Function
        End If

        Dim systemName As String
        systemName = GetSystemFromUploadSheet(sheetName)
        If systemName = "" Then
            MsgBox "Could not detect hospital system from sheet [" & sheetName & "]." & vbNewLine & _
                   "Please check row 2 and verify the BillNo/InvoiceNo value.", vbCritical, "Hospital System Validation"
            AssertUploadSheetsSameHospital = False
            Exit Function
        End If

        If expectedSystem = "" Then
            expectedSystem = systemName
        ElseIf systemName <> expectedSystem Then
            MsgBox "The uploaded files appear to belong to different hospital systems." & vbNewLine & _
                   "Sheet [" & sheetName & "] resolved to: " & systemName & vbNewLine & _
                   "Expected: " & expectedSystem & vbNewLine & vbNewLine & _
                   "Please upload all four files for the same system and try again.", _
                   vbCritical, "Hospital System Mismatch"
            AssertUploadSheetsSameHospital = False
            Exit Function
        End If
    Next i

    SetCurrentHospitalSystem expectedSystem   ' also loads gCurrentHospitalRules
    AssertUploadSheetsSameHospital = True
End Function

Public Function SheetExists(ByVal sheetName As String) As Boolean
    On Error Resume Next
    SheetExists = Not ThisWorkbook.Sheets(sheetName) Is Nothing
    On Error GoTo 0
End Function

' =====================================================
' PRIVATE
' =====================================================

Private Sub EnsureRules()
    If gCurrentHospitalRules Is Nothing Then
        Set gCurrentHospitalRules = GetPayoutRules(gCurrentHospitalSystem)
    End If
End Sub
