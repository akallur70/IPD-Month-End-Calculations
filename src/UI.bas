Attribute VB_Name = "UI"
Option Explicit

Public bSilentMode  As Boolean   ' When True, suppress completion MsgBox in sheet-creation subs
Public gFilterType  As String    ' "" = all, "CASH" = CS bills only, "CREDIT" = CR bills only
Public gTargetWB    As Workbook  ' Nothing = ThisWorkbook, else target cash/credit workbook

' Classification cache — populated by EnsureClassification, cleared by ResetClassification.
' Reset at the top of CreateAllSheets and CreateCashCreditWorkbooks so each full run
' starts fresh. Individual sheet builders that run standalone populate it on first call.
Public gClassDict  As Object   ' ClassifyAllBills result
Public gClassSFNZ  As Object   ' dictSurgFeeNonZero output
Public gClassPNZ   As Object   ' dictPkgNonZero output


' =====================================================
' MODULE 3 - PAYOUTS AND UI
' PayoutsAndUI.bas
'
' All user-facing functionality: payout sheet builders,
' ribbon callbacks, right-click menu, file upload,
' and diagnostic tools.
' Depends on: SharedUtils, CoreProcessing, RulesConfig
'
' NOTE: All FC_* column constants come from SharedUtils.
' All CLR_*, RULE_*, SVC_*, ITEM_*, BCLASS_*, SHEET_*
' constants come from RulesConfig.  No local copies.
' =====================================================

' Payout sheet column counts (layout constants — not business rules)
Public Const SP_COLS  As Long = 36
Public Const PP_COLS  As Long = 33
Public Const PH_COLS  As Long = 25
Public Const ED_COLS  As Long = 16
Public Const IVF_COLS As Long = 14


' Returns True if the bill passes the current filter.
' E-prefix (Casualty) bills always pass.
Public Function BillPassesFilter(ByVal billNo As String) As Boolean
    If gFilterType = "" Then BillPassesFilter = True: Exit Function
    Dim b As String: b = UCase(Trim(billNo))
    ' E-prefix (Casualty) bills only pass on CASH filter — never on CREDIT
    If gFilterType = "CASH" Then
        If Left(b, 1) = "E" Then BillPassesFilter = True: Exit Function
        BillPassesFilter = (InStr(b, "CS") > 0)
    ElseIf gFilterType = "CREDIT" Then
        BillPassesFilter = (InStr(b, "CR") > 0)  ' E-prefix bills do NOT pass credit
    End If
End Function

' Returns the workbook to write sheets into.
Public Function GetTargetWB() As Workbook
    If gTargetWB Is Nothing Then Set GetTargetWB = ThisWorkbook _
    Else Set GetTargetWB = gTargetWB
End Function


' =====================================================
' CLASSIFICATION CACHE HELPERS
' =====================================================
Public Sub EnsureClassification(wsF As Worksheet, lastRowF As Long)
    If gClassDict Is Nothing Then
        Set gClassSFNZ = CreateObject("Scripting.Dictionary"): gClassSFNZ.CompareMode = 1
        Set gClassPNZ  = CreateObject("Scripting.Dictionary"): gClassPNZ.CompareMode = 1
        Set gClassDict = ClassifyAllBills(wsF, lastRowF, gClassSFNZ, gClassPNZ)
    End If
End Sub

Public Sub ResetClassification()
    Set gClassDict = Nothing
    Set gClassSFNZ = Nothing
    Set gClassPNZ  = Nothing
End Sub


' =====================================================
' RIBBON CALLBACKS
' =====================================================
Sub Ribbon_UploadBreakup(control As IRibbonControl)
    UploadFileToSheet "Breakup"
    Call ApplyBreakupDiscount
End Sub
Sub Ribbon_UploadIPBill(control As IRibbonControl):   UploadFileToSheet "IP Bill":  End Sub
Sub Ribbon_UploadCustom(control As IRibbonControl):   UploadFileToSheet "Custom":   End Sub
Sub Ribbon_UploadDSD(control As IRibbonControl):      UploadFileToSheet "DSD":      End Sub
Sub Ribbon_UploadAll(control As IRibbonControl):      Call UploadAllFiles:          End Sub
Sub Ribbon_RunAll(control As IRibbonControl):         RunAll:                        End Sub


' =====================================================
' UPLOAD FILE TO SHEET
' =====================================================
Sub UploadFileToSheet(targetSheetName As String)

    Dim filePath As String, fileExt As String
    Dim wbSource As Workbook, wsSource As Worksheet, wsTarget As Worksheet
    Dim lastRow As Long, lastCol As Long

    filePath = Application.GetOpenFilename( _
        FileFilter:="Data Files (*.xlsx;*.xls;*.csv),*.xlsx;*.xls;*.csv", _
        title:="Select file to load into [" & targetSheetName & "]", _
        MultiSelect:=False)

    If filePath = "False" Or filePath = "" Then
        MsgBox "No file selected. Upload cancelled.", vbExclamation, "Upload Cancelled"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    fileExt = LCase(Right(filePath, 4))
    On Error GoTo UploadError

    If fileExt = ".csv" Then
        Workbooks.Open fileName:=filePath, Format:=6, Delimiter:=",", Local:=True
    Else
        Workbooks.Open fileName:=filePath
    End If

    Set wbSource = ActiveWorkbook
    Set wsSource = wbSource.Sheets(1)
    lastRow = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row
    lastCol = wsSource.Cells(1, wsSource.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then
        MsgBox "The selected file appears to be empty.", vbExclamation, "Empty File"
        wbSource.Close SaveChanges:=False
        GoTo UploadCleanup
    End If

    On Error Resume Next
    Set wsTarget = ThisWorkbook.Sheets(targetSheetName)
    On Error GoTo UploadError

    If wsTarget Is Nothing Then
        Set wsTarget = ThisWorkbook.Sheets.Add
        wsTarget.name = targetSheetName
    End If

    wsTarget.Cells.ClearContents
    wsTarget.Cells.ClearFormats
    wsSource.Range(wsSource.Cells(1, 1), wsSource.Cells(lastRow, lastCol)).Copy
    wsTarget.Cells(1, 1).PasteSpecial Paste:=xlPasteValues
    wsTarget.Cells(1, 1).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    wbSource.Close SaveChanges:=False
    wsTarget.Columns.AutoFit

    ' Set light orange tab for source/working sheets
    Select Case targetSheetName
        Case "DSD", "Custom", "Breakup", "IP Bill", "FinalClean"
            wsTarget.Tab.Color = RGB(255, 204, 153)
    End Select

    Application.ScreenUpdating = True
    Application.EnableEvents = True
    MsgBox "Successfully loaded " & lastRow - 1 & " data rows into [" & _
           targetSheetName & "]", vbInformation, "Upload Complete"
    Exit Sub

UploadError:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    If Not wbSource Is Nothing Then
        On Error Resume Next: wbSource.Close SaveChanges:=False
    End If
    MsgBox "Upload failed: " & Err.Description, vbCritical, "Upload Error"
    Exit Sub

UploadCleanup:
    Application.ScreenUpdating = True
    Application.EnableEvents = True

End Sub


' =====================================================
' UPLOAD ALL FOUR FILES AT ONCE
'
' Opens a multi-select dialog so the user can pick all
' four source files in one go. Each file is matched to
' its target sheet by keywords in the filename
' (case-insensitive, extension stripped):
'
'   Contains "svlh" AND "dsd"      -> Custom
'     e.g. "SVLH DSD Report"
'     (checked first — before plain DSD rule)
'
'   Contains "dept"                -> DSD
'     e.g. "Dept. wise sub dept. wise revenue report"
'
'   Contains "ip bill"             -> IP Bill
'     e.g. "IP Bill Detail Register"
'
'   Contains "breakup"             -> Breakup
'     e.g. "Surgery Breakup Detail Report"
'
' After all files load, ApplyBreakupDiscount runs
' automatically if Breakup was among them.
' A summary message lists what loaded and any issues.
' =====================================================
Sub UploadAllFiles()

    Dim fileList As Variant
    fileList = Application.GetOpenFilename( _
        FileFilter:="Data Files (*.xlsx;*.xls;*.csv),*.xlsx;*.xls;*.csv", _
        title:="Select source files (Breakup, IP Bill, Custom / SVLH DSD, DSD)", _
        MultiSelect:=True)

    ' User cancelled — GetOpenFilename returns Boolean False when cancelled
    If VarType(fileList) = vbBoolean Then
        MsgBox "No files selected. Upload cancelled.", vbExclamation, "Upload Cancelled"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Dim loadedSheets As String
    Dim skippedFiles As String
    Dim breakupLoaded As Boolean
    breakupLoaded = False

    Dim i As Long
    For i = 1 To UBound(fileList)

        Dim filePath As String
        filePath = CStr(fileList(i))

        ' Extract filename only (no path), strip extension, lowercase for matching
        Dim fileName As String
        Dim baseName As String
        fileName = Mid(filePath, InStrRev(filePath, Application.PathSeparator) + 1)
        Dim dotPos As Long: dotPos = InStrRev(fileName, ".")
        If dotPos > 1 Then
            baseName = LCase(Left(fileName, dotPos - 1))
        Else
            baseName = LCase(fileName)
        End If

        ' -----------------------------------------------
        ' ROUTING RULES — evaluated in priority order.
        '
        ' Rule 1 — Custom (SVLH DSD):
        '   filename contains BOTH "svlh" AND "dsd"
        '   Checked before plain DSD rule so
        '   "SVLH DSD Report" does not fall through.
        '
        ' Rule 2 — DSD:
        '   filename contains "dept"
        '   Covers "Dept. wise sub dept. wise revenue report"
        '
        ' Rule 3 — IP Bill:
        '   filename contains "ip bill"
        '   Covers "IP Bill Detail Register"
        '
        ' Rule 4 — Breakup:
        '   filename contains "breakup"
        '   Covers "Surgery Breakup Detail Report"
        ' -----------------------------------------------
        Dim targetSheet As String
        targetSheet = ""

        If InStr(baseName, "svlh") > 0 And InStr(baseName, "dsd") > 0 Then
            targetSheet = "Custom"
        ElseIf InStr(baseName, "dept") > 0 Then
            targetSheet = "DSD"
        ElseIf InStr(baseName, "ip bill") > 0 Then
            targetSheet = "IP Bill"
        ElseIf InStr(baseName, "breakup") > 0 Then
            targetSheet = "Breakup"
        End If

        ' No keyword matched — ask user rather than silently skipping
        If targetSheet = "" Then
            Dim choice As String
            choice = InputBox( _
                "Could not identify the target sheet for:" & vbNewLine & vbNewLine & _
                "  " & fileName & vbNewLine & vbNewLine & _
                "Type the target sheet name and press OK:" & vbNewLine & _
                "(Breakup  /  IP Bill  /  Custom  /  DSD)" & vbNewLine & vbNewLine & _
                "Leave blank and press OK to skip this file.", _
                "Identify File", "")
            targetSheet = Trim(choice)
            If targetSheet = "" Then
                skippedFiles = skippedFiles & "  - " & fileName & " (skipped by user)" & vbNewLine
                GoTo NextFile
            End If
        End If

        ' Load the file into the resolved target sheet
        Dim rowsLoaded As Long
        rowsLoaded = LoadFileIntoSheet(filePath, targetSheet)

        If rowsLoaded > 0 Then
            loadedSheets = loadedSheets & "  - " & targetSheet & _
                           "  (" & rowsLoaded & " rows)  <-  " & fileName & vbNewLine
            If targetSheet = "Breakup" Then breakupLoaded = True
        Else
            skippedFiles = skippedFiles & "  - " & fileName & _
                           " -> [" & targetSheet & "] failed or empty" & vbNewLine
        End If

NextFile:
    Next i

    ' Validate that all four uploaded source sheets belong to the same system.
    If Not AssertUploadSheetsSameHospital() Then
        Application.Calculation = xlCalculationAutomatic
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Exit Sub
    End If

    ' Run discount logic if Breakup was loaded
    If breakupLoaded Then Call ApplyBreakupDiscount

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

    ' Summary message
    Dim msg As String
    msg = "Bulk upload complete." & vbNewLine & vbNewLine
    If loadedSheets <> "" Then
        msg = msg & "Loaded successfully:" & vbNewLine & loadedSheets
    End If
    If skippedFiles <> "" Then
        msg = msg & vbNewLine & "Issues / skipped:" & vbNewLine & skippedFiles
    End If

    MsgBox msg, IIf(skippedFiles <> "", vbExclamation, vbInformation), "Bulk Upload Complete"

End Sub


' =====================================================
' INTERNAL HELPER: LOAD ONE FILE INTO A NAMED SHEET
'
' Shared by UploadFileToSheet (single) and
' UploadAllFiles (bulk) — copy/paste logic lives once.
' Returns data rows loaded, or 0 on failure/empty.
' =====================================================
Private Function LoadFileIntoSheet(ByVal filePath As String, _
                                    ByVal targetSheetName As String) As Long

    Dim wbSource  As Workbook
    Dim wsSource  As Worksheet
    Dim wsTarget  As Worksheet
    Dim lastRow   As Long
    Dim lastCol   As Long
    Dim fileExt   As String

    On Error GoTo LoadError

    fileExt = LCase(Right(filePath, 4))

    If fileExt = ".csv" Then
        Workbooks.Open fileName:=filePath, Format:=6, Delimiter:=",", Local:=True
    Else
        Workbooks.Open fileName:=filePath
    End If

    Set wbSource = ActiveWorkbook
    Set wsSource = wbSource.Sheets(1)
    lastRow = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row
    lastCol = wsSource.Cells(1, wsSource.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then
        wbSource.Close SaveChanges:=False
        LoadFileIntoSheet = 0
        Exit Function
    End If

    On Error Resume Next
    Set wsTarget = ThisWorkbook.Sheets(targetSheetName)
    On Error GoTo LoadError

    If wsTarget Is Nothing Then
        Set wsTarget = ThisWorkbook.Sheets.Add
        wsTarget.name = targetSheetName
    End If

    wsTarget.Cells.ClearContents
    wsTarget.Cells.ClearFormats
    wsSource.Range(wsSource.Cells(1, 1), wsSource.Cells(lastRow, lastCol)).Copy
    wsTarget.Cells(1, 1).PasteSpecial Paste:=xlPasteValues
    wsTarget.Cells(1, 1).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    wbSource.Close SaveChanges:=False
    wsTarget.Columns.AutoFit

    ' Set light orange tab for source/working sheets
    Select Case targetSheetName
        Case "DSD", "Custom", "Breakup", "IP Bill", "FinalClean"
            wsTarget.Tab.Color = RGB(255, 204, 153)
    End Select

    LoadFileIntoSheet = lastRow - 1
    Exit Function

LoadError:
    If Not wbSource Is Nothing Then
        On Error Resume Next: wbSource.Close SaveChanges:=False
    End If
    LoadFileIntoSheet = 0

End Function


' =====================================================
' RIGHT-CLICK CONTEXT MENU
' =====================================================
Sub CreateDocCalcMenu()

    Dim ctxMenu As CommandBar
    Dim topMenu As CommandBarPopup
    Dim subMenu As CommandBarPopup
    Dim indSheets As CommandBarPopup
    Dim utility As CommandBarPopup
    Dim btn As CommandBarButton

    Call RemoveDocCalcMenu
    Set ctxMenu = Application.CommandBars("Cell")

    Set topMenu = ctxMenu.Controls.Add(Type:=msoControlPopup, Before:=1, Temporary:=True)
    topMenu.Caption = "Doc Calculations"
    topMenu.tag = "DocCalcMenu"
    topMenu.BeginGroup = False

    ' ---- Upload Files submenu ----
    Set subMenu = topMenu.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    subMenu.Caption = "Upload Files"

    Set btn = subMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload All (4 Files)": btn.FaceId = 1037: btn.OnAction = "MenuUploadAll"

    Set btn = subMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload Custom":   btn.FaceId = 1037: btn.OnAction = "MenuUploadCustom"

    Set btn = subMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload Breakup":  btn.FaceId = 1037: btn.OnAction = "MenuUploadBreakup"

    Set btn = subMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload IP Bill":  btn.FaceId = 1037: btn.OnAction = "MenuUploadIPBill"

    Set btn = subMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload DSD":      btn.FaceId = 1037: btn.OnAction = "MenuUploadDSD"

    ' ---- Core processing ----
    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create FinalClean": btn.FaceId = 186: btn.BeginGroup = True: btn.OnAction = "MenuCreateFinalClean"

    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Cash & Credit xls": btn.FaceId = 749: btn.BeginGroup = False: btn.OnAction = "MenuCreateCashCredit"

    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create All Sheets": btn.FaceId = 186: btn.BeginGroup = False: btn.OnAction = "MenuCreateAllSheets"

    ' ---- Create Individual Sheets submenu ----
    Set indSheets = topMenu.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    indSheets.Caption = "Create Ind Sheets"
    indSheets.BeginGroup = True

    Set btn = indSheets.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "ED":            btn.FaceId = 1823: btn.OnAction = "MenuEDBills"

    Set btn = indSheets.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "IVF":           btn.FaceId = 1823: btn.OnAction = "MenuIVFBills"

    Set btn = indSheets.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "IPD Radio":     btn.FaceId = 1823: btn.OnAction = "MenuIPDRadio"

    Set btn = indSheets.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Builtup":       btn.FaceId = 1823: btn.OnAction = "MenuBuiltupAll"

    Set btn = indSheets.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Package":       btn.FaceId = 1823: btn.OnAction = "MenuPackagePayouts"

    Set btn = indSheets.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Physicians":    btn.FaceId = 1823: btn.OnAction = "MenuPhysicianPayouts"

    Set btn = indSheets.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Lactation":     btn.FaceId = 1823: btn.OnAction = "MenuLactation"

    Set btn = indSheets.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Doc Payouts":   btn.FaceId = 1823: btn.OnAction = "MenuDocPayout"

    Set btn = indSheets.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Single Sheet":  btn.FaceId = 1823: btn.OnAction = "MenuSingleSheet"

    ' ---- Utility submenu ----
    Set utility = topMenu.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    utility.Caption = "Utility"
    utility.BeginGroup = True

    Set btn = utility.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Delete Old Data":     btn.FaceId = 1746: btn.OnAction = "MenuDeleteOldData"

    Set btn = utility.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Delete Created Sheets":     btn.FaceId = 1746: btn.OnAction = "MenuDeleteCreatedSheets"

    Set btn = utility.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Delete Beyond FinalClean":  btn.FaceId = 1746: btn.OnAction = "MenuDeleteBeyondFinalClean"

    Set btn = utility.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Delete All Modules":  btn.FaceId = 1746: btn.OnAction = "MenuDeleteAllModules"

    Set btn = utility.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Import All Modules":  btn.FaceId = 1721: btn.OnAction = "MenuImportAllModules"

    ' ---- Navigation items ----
    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Go to Payout Row":   btn.FaceId = 1289: btn.BeginGroup = True: btn.OnAction = "MenuGoToPayoutRow"

    Set btn = topMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Back to FinalClean": btn.FaceId = 1288: btn.BeginGroup = False: btn.OnAction = "MenuBackToFinalClean"

    ' ---- Duplicate at bottom of context menu ----
    Dim botMenu As CommandBarPopup
    Set botMenu = ctxMenu.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    botMenu.Caption = "Doc Calculations"
    botMenu.tag = "DocCalcMenu"
    botMenu.BeginGroup = True

    Dim subMenu2 As CommandBarPopup
    Set subMenu2 = botMenu.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    subMenu2.Caption = "Upload Files"

    Set btn = subMenu2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload All (4 Files)": btn.FaceId = 1037: btn.OnAction = "MenuUploadAll"

    Set btn = subMenu2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload Custom":   btn.FaceId = 1037: btn.OnAction = "MenuUploadCustom"

    Set btn = subMenu2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload Breakup":  btn.FaceId = 1037: btn.OnAction = "MenuUploadBreakup"

    Set btn = subMenu2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload IP Bill":  btn.FaceId = 1037: btn.OnAction = "MenuUploadIPBill"

    Set btn = subMenu2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Upload DSD":      btn.FaceId = 1037: btn.OnAction = "MenuUploadDSD"

    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create FinalClean": btn.FaceId = 186: btn.BeginGroup = True: btn.OnAction = "MenuCreateFinalClean"

    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create Cash & Credit xls": btn.FaceId = 749: btn.BeginGroup = False: btn.OnAction = "MenuCreateCashCredit"

    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Create All Sheets": btn.FaceId = 186: btn.BeginGroup = False: btn.OnAction = "MenuCreateAllSheets"

    Dim indSheets2 As CommandBarPopup
    Set indSheets2 = botMenu.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    indSheets2.Caption = "Create Ind Sheets"
    indSheets2.BeginGroup = True

    Set btn = indSheets2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "ED":            btn.FaceId = 1823: btn.OnAction = "MenuEDBills"

    Set btn = indSheets2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "IVF":           btn.FaceId = 1823: btn.OnAction = "MenuIVFBills"

    Set btn = indSheets2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "IPD Radio":     btn.FaceId = 1823: btn.OnAction = "MenuIPDRadio"

    Set btn = indSheets2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Builtup":       btn.FaceId = 1823: btn.OnAction = "MenuBuiltupAll"

    Set btn = indSheets2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Package":       btn.FaceId = 1823: btn.OnAction = "MenuPackagePayouts"

    Set btn = indSheets2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Physicians":    btn.FaceId = 1823: btn.OnAction = "MenuPhysicianPayouts"

    Set btn = indSheets2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Lactation":     btn.FaceId = 1823: btn.OnAction = "MenuLactation"

    Set btn = indSheets2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Doc Payouts":   btn.FaceId = 1823: btn.OnAction = "MenuDocPayout"

    Set btn = indSheets2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Single Sheet":  btn.FaceId = 1823: btn.OnAction = "MenuSingleSheet"

    Dim utility2 As CommandBarPopup
    Set utility2 = botMenu.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    utility2.Caption = "Utility"
    utility2.BeginGroup = True

    Set btn = utility2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Delete Old Data":     btn.FaceId = 1746: btn.OnAction = "MenuDeleteOldData"

    Set btn = utility2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Delete Created Sheets":     btn.FaceId = 1746: btn.OnAction = "MenuDeleteCreatedSheets"

    Set btn = utility2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Delete Beyond FinalClean":  btn.FaceId = 1746: btn.OnAction = "MenuDeleteBeyondFinalClean"

    Set btn = utility2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Delete All Modules":  btn.FaceId = 1746: btn.OnAction = "MenuDeleteAllModules"

    Set btn = utility2.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Import All Modules":  btn.FaceId = 1721: btn.OnAction = "MenuImportAllModules"

    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Go to Payout Row":   btn.FaceId = 1289: btn.BeginGroup = True: btn.OnAction = "MenuGoToPayoutRow"

    Set btn = botMenu.Controls.Add(Type:=msoControlButton, Temporary:=True)
    btn.Caption = "Back to FinalClean": btn.FaceId = 1288: btn.OnAction = "MenuBackToFinalClean"

End Sub

Sub RemoveDocCalcMenu()
    Dim ctrl As CommandBarControl
    On Error Resume Next
    For Each ctrl In Application.CommandBars("Cell").Controls
        If ctrl.tag = "DocCalcMenu" Then ctrl.Delete
    Next ctrl
    On Error GoTo 0
End Sub


' =====================================================
' MENU ACTION WRAPPERS
' =====================================================
Sub MenuUploadBreakup()
    UploadFileToSheet "Breakup"
    Call ApplyBreakupDiscount
End Sub
Sub MenuUploadIPBill():     UploadFileToSheet "IP Bill":  End Sub
Sub MenuUploadCustom():     UploadFileToSheet "Custom":   End Sub
Sub MenuUploadDSD():        UploadFileToSheet "DSD":      End Sub
Sub MenuUploadAll():        Call UploadAllFiles:          End Sub
Sub MenuCreateAllSheets():  Call CreateAllSheets:         End Sub
Sub MenuEDBills():          Call CreateEDBills:           End Sub
Sub MenuIVFBills():         Call CreateIVFBills:          End Sub
Sub MenuIPDRadio():         Call CreateIPDRadio:          End Sub
Sub MenuBuiltupAll():       Call CreateAllBuiltupSheets:   End Sub
Sub MenuPackagePayouts():   Call CreateAllPackageSheets:  End Sub
Sub MenuPhysicianPayouts(): Call CreateAllPhysicianSheets: End Sub
Sub MenuLactation():        Call CreateLactation:          End Sub
Sub MenuDocPayout():        Call CreateDocPayout:         End Sub
Sub MenuSingleSheet():      Call CreateSingleSheet:       End Sub
Sub MenuCashCreditWB():     Call CreateCashCreditWorkbooks: End Sub
Sub MenuGoToPayoutRow():    Call NavGoToPayoutRow:        End Sub


' =====================================================
' CREATE ALL SHEETS ORCHESTRATOR
' Runs all six payout sheet groups in sequence.
' =====================================================
Sub CreateAllSheets()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Call ResetClassification
    bSilentMode = True
    Call CreateEDBills
    If IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_IVF) Then Call CreateIVFBills
    Call CreateIPDRadio
    Call CreateAllBuiltupSheets
    Call CreateAllPackageSheets
    Call CreateAllPhysicianSheets
    If IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_LACTATION) Then Call CreateLactation
    If UCase(GetCurrentHospitalSystem()) = UCase(SYS_BORSE) Then Call ArrangeBorseSheets(GetTargetWB(), True)
    If UCase(GetCurrentHospitalSystem()) = UCase(SYS_AUNDH) Then Call ArrangeAundhSheets(GetTargetWB(), True)
    bSilentMode = False
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "All Sheets created successfully!", vbInformation, "Create All Sheets"
End Sub
Sub MenuBackToFinalClean(): Call NavBackToFinalClean:     End Sub

Sub MenuCreateFinalClean():   Call RunAll:                  End Sub
Sub MenuCreateCashCredit():   Call CreateCashCreditWorkbooks: End Sub
Sub MenuDeleteOldData():         Call DeleteOldData:              End Sub
Sub MenuDeleteCreatedSheets():      Call DeleteCreatedSheets:           End Sub
Sub MenuDeleteBeyondFinalClean():   Call DeleteBeyondFinalClean:        End Sub
Sub MenuDeleteAllModules():         Call impex.DeleteAllModulesExceptImpex: End Sub
Sub MenuImportAllModules():   Call impex.ImportAllModules:  End Sub

Sub DeleteOldData()
    Dim result As VbMsgBoxResult
    result = MsgBox("This will delete all data in Custom, Breakup, IP Bill, and DSD sheets. Continue?", vbYesNo + vbQuestion, "Delete Old Data")
    If result <> vbYes Then Exit Sub

    Dim ws As Worksheet
    Dim sheetNames As Variant
    Dim i As Long

    sheetNames = Array("Custom", "Breakup", "IP Bill", "DSD")

    Application.DisplayAlerts = False
    On Error Resume Next

    For i = LBound(sheetNames) To UBound(sheetNames)
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Sheets(CStr(sheetNames(i)))
        On Error GoTo 0

        If Not ws Is Nothing Then
            ws.Delete
            ' Recreate empty sheet
            Dim newWs As Worksheet
            Set newWs = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
            newWs.Name = CStr(sheetNames(i))
            newWs.Tab.Color = RGB(200, 200, 200)
        End If
    Next i

    On Error GoTo 0
    Application.DisplayAlerts = True

    MsgBox "All data deleted. Custom, Breakup, IP Bill, and DSD sheets recreated.", vbInformation, "Delete Old Data"
End Sub

Sub DeleteCreatedSheets()
    Dim result As VbMsgBoxResult
    result = MsgBox("This will delete FinalClean and all generated payout sheets." & vbCrLf & _
                    "The 4 source sheets (Custom, Breakup, IP Bill, DSD) will be kept." & vbCrLf & vbCrLf & _
                    "Continue?", vbYesNo + vbQuestion, "Delete Created Sheets")
    If result <> vbYes Then Exit Sub

    Dim sheetNames As Variant
    sheetNames = Array( _
        SHEET_FINALCLEAN, _
        SHEET_SURGEON, _
        SHEET_BLDUP_SURGEONS, SHEET_BLDUP_ASST, SHEET_BLDUP_CONSULT, SHEET_BLDUP_PROC, SHEET_BLDUP_ANA, _
        SHEET_PKG_SURGEONS, SHEET_PKG_MTP, SHEET_PKG_PROC, _
        SHEET_PHYS_PRIMARY, SHEET_PHYS_CROSSVISITS, SHEET_PHYS_PROC, _
        SHEET_PACKAGE, SHEET_CASUALTY, SHEET_IVF, SHEET_PHYSICIAN, _
        SHEET_IPD_RADIO, SHEET_2D_ECHO, SHEET_LACTATION, SHEET_EQUIPMENT, SHEET_DAILY_VISIT, _
        "Doc Payout")

    Application.DisplayAlerts = False
    Dim i As Long, ws As Worksheet
    For i = LBound(sheetNames) To UBound(sheetNames)
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Sheets(CStr(sheetNames(i)))
        On Error GoTo 0
        If Not ws Is Nothing Then ws.Delete
    Next i
    Application.DisplayAlerts = True

    Call ResetClassification

    MsgBox "All generated sheets deleted.", vbInformation, "Delete Created Sheets"
End Sub

Sub DeleteBeyondFinalClean()
    Dim result As VbMsgBoxResult
    result = MsgBox("This will delete all generated payout sheets." & vbCrLf & _
                    "FinalClean and the 4 source sheets will be kept." & vbCrLf & vbCrLf & _
                    "Continue?", vbYesNo + vbQuestion, "Delete Beyond FinalClean")
    If result <> vbYes Then Exit Sub

    Dim sheetNames As Variant
    sheetNames = Array( _
        SHEET_SURGEON, _
        SHEET_BLDUP_SURGEONS, SHEET_BLDUP_ASST, SHEET_BLDUP_CONSULT, SHEET_BLDUP_PROC, SHEET_BLDUP_ANA, _
        SHEET_PKG_SURGEONS, SHEET_PKG_MTP, SHEET_PKG_PROC, _
        SHEET_PHYS_PRIMARY, SHEET_PHYS_CROSSVISITS, SHEET_PHYS_PROC, SHEET_CONSULTATIONS, _
        SHEET_PACKAGE, SHEET_CASUALTY, SHEET_IVF, SHEET_PHYSICIAN, _
        SHEET_IPD_RADIO, SHEET_2D_ECHO, SHEET_LACTATION, SHEET_EQUIPMENT, SHEET_DAILY_VISIT, _
        "Doc Payout")

    Application.DisplayAlerts = False
    Dim i As Long, ws As Worksheet
    For i = LBound(sheetNames) To UBound(sheetNames)
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Sheets(CStr(sheetNames(i)))
        On Error GoTo 0
        If Not ws Is Nothing Then ws.Delete
    Next i
    Application.DisplayAlerts = True

    MsgBox "All payout sheets deleted. FinalClean retained.", vbInformation, "Delete Beyond FinalClean"
End Sub


' =====================================================
' NAVIGATION: GO TO PAYOUT ROW
'
' Works from any sheet. Reads the UHID from the
' active cell (or from col A/B depending on sheet).
' Routes to the correct payout sheet using
' ClassifyAllBills, then scrolls to and selects
' the first row in col B that matches the UHID.
'
' Sheet    | UHID column
' ---------+------------
' FinalClean      | A (col 1)
' Surgeon Payouts | B (col 2)
' Package Payouts | B (col 2)
' Casualty        | B (col 2)
' Physician Payouts| B (col 2)
' Any other       | active cell value used directly
' =====================================================
Sub NavGoToPayoutRow()

    Dim srcSheet   As String: srcSheet = ActiveSheet.Name
    Dim uhid       As String
    Dim billNo     As String
    Dim allSheets(16) As String
    Dim foundSheet As String: foundSheet = ""
    Dim foundRow   As Long:   foundRow   = 0
    Dim i          As Long
    Dim r          As Long
    Dim lastR      As Long
    Dim rc         As Long
    Dim ws         As Worksheet
    Dim origColor  As Long

    ' ---- Read UHID + BillNo from current location ----
    ' FinalClean: UHID=col1, BillNo=col4
    ' Any payout sheet: UHID=col2, BillNo=col4
    If UCase(Trim(srcSheet)) = UCase(SHEET_FINALCLEAN) Then
        uhid   = Trim(CStr(ActiveSheet.Cells(ActiveCell.Row, 1).Value))
        billNo = Trim(CStr(ActiveSheet.Cells(ActiveCell.Row, 4).Value))
    Else
        uhid   = Trim(CStr(ActiveSheet.Cells(ActiveCell.Row, 2).Value))
        billNo = Trim(CStr(ActiveSheet.Cells(ActiveCell.Row, 4).Value))
    End If

    If uhid = "" Then
        MsgBox "No UHID found in the selected row. Please click a data row.", _
               vbExclamation, "Go to Payout Row"
        Exit Sub
    End If

    ' ---- All payout sheets to search (in display order) ----
    allSheets(0)  = SHEET_BLDUP_SURGEONS
    allSheets(1)  = SHEET_BLDUP_ASST
    allSheets(2)  = SHEET_BLDUP_CONSULT
    allSheets(3)  = SHEET_BLDUP_PROC
    allSheets(4)  = SHEET_BLDUP_ANA
    allSheets(5)  = SHEET_EQUIPMENT
    allSheets(6)  = SHEET_DAILY_VISIT
    allSheets(7)  = SHEET_PKG_SURGEONS
    allSheets(8)  = SHEET_PKG_MTP
    allSheets(9)  = SHEET_PKG_PROC
    allSheets(10) = SHEET_PHYS_PRIMARY
    allSheets(11) = SHEET_PHYS_CROSSVISITS
    allSheets(12) = SHEET_PHYS_PROC
    allSheets(13) = SHEET_CASUALTY
    allSheets(14) = SHEET_IVF
    allSheets(15) = SHEET_IPD_RADIO
    allSheets(16) = SHEET_2D_ECHO

    ' ---- Pass 1: strict match on UHID + BillNo ----
    If billNo <> "" Then
        For i = 0 To 16
            Set ws = Nothing
            On Error Resume Next
            Set ws = ThisWorkbook.Sheets(allSheets(i))
            On Error GoTo 0
            If ws Is Nothing Then GoTo P1Next

            lastR = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
            For r = 2 To lastR
                rc = ws.Cells(r, 1).Interior.Color
                If rc = CLR_SEC_HDR Then GoTo P1Row
                If rc = CLR_ROW_HDR Then GoTo P1Row
                If UCase(Trim(CStr(ws.Cells(r, 2).Value))) = UCase(uhid) Then
                    If UCase(Trim(CStr(ws.Cells(r, 4).Value))) = UCase(billNo) Then
                        foundSheet = allSheets(i): foundRow = r
                        GoTo NavFound
                    End If
                End If
P1Row:
            Next r
P1Next:
        Next i
    End If

    ' ---- Pass 2: UHID-only fallback ----
    For i = 0 To 16
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Sheets(allSheets(i))
        On Error GoTo 0
        If ws Is Nothing Then GoTo P2Next

        lastR = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
        For r = 2 To lastR
            rc = ws.Cells(r, 1).Interior.Color
            If rc = CLR_SEC_HDR Then GoTo P2Row
            If rc = CLR_ROW_HDR Then GoTo P2Row
            If UCase(Trim(CStr(ws.Cells(r, 2).Value))) = UCase(uhid) Then
                foundSheet = allSheets(i): foundRow = r
                GoTo NavFound
            End If
P2Row:
        Next r
P2Next:
    Next i

    MsgBox "UHID [" & uhid & "] was not found in any payout sheet." & vbNewLine & _
           "Please generate the payout sheets first.", _
           vbExclamation, "Go to Payout Row"
    Exit Sub

NavFound:
    Set ws = ThisWorkbook.Sheets(foundSheet)
    ws.Activate
    Application.GoTo Reference:=ws.Cells(foundRow, 2), Scroll:=True
    ws.Cells(foundRow, 2).Select

    origColor = ws.Cells(foundRow, 1).Interior.Color
    ws.Rows(foundRow).Interior.Color = RGB(198, 239, 206)
    Application.Wait Now + TimeValue("00:00:01")
    If origColor = CLR_SUMMARY Then
        ws.Rows(foundRow).Interior.Color = CLR_SUMMARY
    Else
        ws.Rows(foundRow).Interior.ColorIndex = xlColorIndexNone
    End If

End Sub


' =====================================================
' NAVIGATION: BACK TO FINALCLEAN
'
' Works from any payout sheet. Reads UHID (col B) and
' BillNo (col D) from the active row, then jumps to the
' matching orange summary row in FinalClean.
' Falls back to first UHID match if no BillNo match found.
' =====================================================
Sub NavBackToFinalClean()

    Dim wsF      As Worksheet
    Dim uhid     As String
    Dim billNo   As String
    Dim lastRowF As Long
    Dim foundRow As Long: foundRow = 0
    Dim r        As Long
    Dim origColor As Long

    ' ---- Get UHID (col B) and BillNo (col D) from active row ----
    uhid   = Trim(CStr(ActiveSheet.Cells(ActiveCell.Row, 2).Value))
    billNo = Trim(CStr(ActiveSheet.Cells(ActiveCell.Row, 4).Value))

    If uhid = "" Then
        MsgBox "No UHID found in column B of the selected row." & vbNewLine & _
               "Please click a data row in a payout sheet.", _
               vbExclamation, "Back to FinalClean"
        Exit Sub
    End If

    ' ---- Locate FinalClean ----
    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0

    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found. Please run All Modules first.", _
               vbExclamation, "Back to FinalClean"
        Exit Sub
    End If

    lastRowF = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row

    ' ---- Pass 1: orange summary row matching UHID + BillNo ----
    If billNo <> "" Then
        For r = 2 To lastRowF
            If wsF.Cells(r, 1).Interior.Color = CLR_SUMMARY Then
                If UCase(Trim(CStr(wsF.Cells(r, 1).Value))) = UCase(uhid) Then
                    If UCase(Trim(CStr(wsF.Cells(r, 4).Value))) = UCase(billNo) Then
                        foundRow = r
                        Exit For
                    End If
                End If
            End If
        Next r
    End If

    ' ---- Pass 2: first row matching UHID (any colour) ----
    If foundRow = 0 Then
        For r = 2 To lastRowF
            If UCase(Trim(CStr(wsF.Cells(r, 1).Value))) = UCase(uhid) Then
                foundRow = r
                Exit For
            End If
        Next r
    End If

    If foundRow = 0 Then
        MsgBox "UHID [" & uhid & "] was not found in FinalClean.", _
               vbExclamation, "Back to FinalClean"
        Exit Sub
    End If

    ' ---- Navigate ----
    wsF.Activate
    Application.GoTo Reference:=wsF.Cells(foundRow, 1), Scroll:=True
    wsF.Cells(foundRow, 1).Select

    origColor = wsF.Cells(foundRow, 1).Interior.Color
    wsF.Rows(foundRow).Interior.Color = RGB(198, 239, 206)
    Application.Wait Now + TimeValue("00:00:01")
    If origColor = CLR_SUMMARY Then
        wsF.Rows(foundRow).Interior.Color = CLR_SUMMARY
    Else
        wsF.Rows(foundRow).Interior.ColorIndex = xlColorIndexNone
    End If

End Sub


' =====================================================
' HELPER: APPLY ROW HIGHLIGHT BASED ON LOS, COMPANY AND BILL NO
'   LOS <= RULE_LOS_THRESHOLD AND Corp+CR -> CLR_BOTH   (purple)
'   LOS <= RULE_LOS_THRESHOLD only         -> CLR_LOS    (yellow)
'   Corp+CR only                           -> CLR_CORP   (blue)
'   All other cases                        -> no highlight
' Colours cols 1 through maxHighlightCol.
' losVal: pass the numeric LOS value for the row (or "" if unknown).
' =====================================================
Sub ApplySPRowHighlight(ws As Worksheet, rowNum As Long, _
                         billNo As String, compName As String, _
                         maxHighlightCol As Long, _
                         Optional losVal As Variant = "")
    Dim hasCorp   As Boolean
    Dim hasCR     As Boolean
    Dim hasLOS    As Boolean

    hasCorp = (Trim(compName) <> "")
    hasCR = (InStr(1, UCase(Trim(billNo)), "CR") > 0)
    hasLOS = False
    If IsNumeric(losVal) Then hasLOS = (CDbl(losVal) <= RULE_LOS_THRESHOLD)

    Dim rowColor As Long
    If hasLOS And (hasCorp And hasCR) Then
        rowColor = CLR_BOTH
    ElseIf hasLOS Then
        rowColor = CLR_LOS
    ElseIf hasCorp And hasCR Then
        rowColor = CLR_CORP
    Else
        Exit Sub   ' no highlight
    End If

    ws.Range(ws.Cells(rowNum, 1), ws.Cells(rowNum, maxHighlightCol)).Interior.Color = rowColor
End Sub


' =====================================================
' HELPER: GET HIGHLIGHT BUCKET (0=no blue, 1=blue)
' Used to sort rows within a doctor group before writing.
' Blue = Company present AND BillNo contains "CR" -> written last.
' All others -> written first.
' =====================================================
Function GetHighlightBucket(billNo As String, compName As String) As Long
    Dim hasCorp As Boolean
    Dim hasCR   As Boolean
    hasCorp = (Trim(compName) <> "")
    hasCR = (InStr(1, UCase(Trim(billNo)), "CR") > 0)
    If hasCorp And hasCR Then
        GetHighlightBucket = 1   ' Blue -> last
    Else
        GetHighlightBucket = 0   ' No highlight -> first
    End If
End Function


' =====================================================
' BUILTUP ALL SHEETS ORCHESTRATOR
' =====================================================
Sub CreateAllBuiltupSheets()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    If UCase(GetCurrentHospitalSystem()) = UCase(SYS_BORSE) Then
        Call CreateBuiltupAnaesthetists
        Call CreateBuiltupProcedures
        Call CreateBuiltupConsultations
        Call CreateBuiltupAsstSurgeons
        Call CreateBuiltupSurgeons
        Call CreateBorseEquipmentSheet
    Else
        Call CreateBuiltupSurgeons
        Call CreateBuiltupAsstSurgeons
        Call CreateBuiltupConsultations
        Call CreateBuiltupProcedures
        Call CreateBuiltupAnaesthetists
        If IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_DAILY_VISIT) Then Call CreateDailyVisit
    End If
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If Not bSilentMode Then MsgBox "All Builtup sheets created successfully!", vbInformation, "Builtup Sheets"
End Sub


' =====================================================
' PACKAGE ALL SHEETS ORCHESTRATOR
' =====================================================
Sub CreateAllPackageSheets()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Call CreatePkgSurgeons
    Call CreatePkgMTP
    Call CreatePkgProcedures
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If Not bSilentMode Then MsgBox "All Package sheets created successfully!", vbInformation, "Package Sheets"
End Sub


' =====================================================
' PHYSICIAN ALL SHEETS ORCHESTRATOR
' =====================================================
Sub CreateAllPhysicianSheets()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Call CreatePhysPrimary
    Call CreatePhysCrossVisits
    Call CreatePhysProc
    If IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_CONSULTATIONS) Then Call CreateConsultations
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    If Not bSilentMode Then MsgBox "All Physician sheets created successfully!", vbInformation, "Physician Sheets"
End Sub


' =====================================================
' CREATE CASH AND CREDIT WORKBOOKS
'
' Builds two workbooks directly from FinalClean using
' the same sheet builders as CreateAllSheets, with a
' CS/CR bill number filter applied:
'
'   Builtup_Cash_YYYYMMDD.xlsx   — bills containing CS
'   Builtup_Credit_YYYYMMDD.xlsx — bills containing CR
'
' Casualty (E-prefix) goes into Cash workbook only.
' Must be run after RunAll (FinalClean must exist).
' =====================================================
Sub CreateCashCreditWorkbooks()

    Dim wsF As Worksheet
    On Error Resume Next
    Set wsF = ThisWorkbook.Sheets(SHEET_FINALCLEAN)
    On Error GoTo 0
    If wsF Is Nothing Then
        MsgBox "FinalClean sheet not found." & vbNewLine & _
               "Please run 'Run All Modules' first.", _
               vbExclamation, "Create Cash/Credit Workbooks"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Call ResetClassification
    bSilentMode = True

    Dim saveDir As String: saveDir = ThisWorkbook.Path
    If Right(saveDir, 1) <> "\" Then saveDir = saveDir & "\"
    Dim ds As String: ds = Format(Now(), "YYYYMMDD")
    Dim cashPath   As String: cashPath = saveDir & "Builtup_Cash_" & ds & ".xlsx"
    Dim creditPath As String: creditPath = saveDir & "Builtup_Credit_" & ds & ".xlsx"

    Dim wbCash   As Workbook: Set wbCash = Workbooks.Add
    Dim wbCredit As Workbook: Set wbCredit = Workbooks.Add

    Application.DisplayAlerts = False
    Do While wbCash.Sheets.Count > 1:   wbCash.Sheets(wbCash.Sheets.Count).Delete:   Loop
    Do While wbCredit.Sheets.Count > 1: wbCredit.Sheets(wbCredit.Sheets.Count).Delete: Loop
    Application.DisplayAlerts = True
    wbCash.Sheets(1).name = "_tmp"
    wbCredit.Sheets(1).name = "_tmp"

    Dim p As Long
    For p = 0 To 1
        If p = 0 Then
            gFilterType = "CASH":   Set gTargetWB = wbCash
        Else
            gFilterType = "CREDIT": Set gTargetWB = wbCredit
        End If
        ThisWorkbook.Activate

        If p = 0 Then Call CreateEDBills   ' Casualty — cash only
        Call CreateIVFBills
        If UCase(GetCurrentHospitalSystem()) = UCase(SYS_BORSE) Then
            ' Borse tab order (left→right): Phys → Pkg → Builtup → Equipment → IPD Radio
            Call CreatePhysPrimary
            Call CreatePhysCrossVisits
            Call CreatePhysProc
            Call CreatePkgSurgeons
            Call CreatePkgMTP
            Call CreatePkgProcedures
            Call CreateBuiltupAnaesthetists
            Call CreateBuiltupProcedures
            Call CreateBuiltupConsultations
            Call CreateBuiltupAsstSurgeons
            Call CreateBuiltupSurgeons
            Call CreateBorseEquipmentSheet
            Call CreateIPDRadio
            Call ArrangeBorseSheets(GetTargetWB(), p = 0)
        Else
            Call CreateIPDRadio
            Call CreateBuiltupSurgeons
            Call CreateBuiltupAsstSurgeons
            Call CreateBuiltupConsultations
            Call CreateBuiltupProcedures
            Call CreateBuiltupAnaesthetists
            If IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_DAILY_VISIT) Then Call CreateDailyVisit
            Call CreatePkgSurgeons
            Call CreatePkgMTP
            Call CreatePkgProcedures
            Call CreatePhysPrimary
            Call CreatePhysCrossVisits
            Call CreatePhysProc
            If IsSheetApplicable(GetCurrentHospitalSystem(), SHEET_CONSULTATIONS) Then Call CreateConsultations
            If UCase(GetCurrentHospitalSystem()) = UCase(SYS_AUNDH) Then Call ArrangeAundhSheets(GetTargetWB(), p = 0)
        End If
    Next p

    gFilterType = ""
    Set gTargetWB = Nothing
    bSilentMode = False

    Application.DisplayAlerts = False
    On Error Resume Next
    ' Remove _tmp. Only delete if other sheets exist (Excel won't delete last sheet)
    Application.DisplayAlerts = False
    If wbCash.Sheets.Count > 1 Then wbCash.Sheets("_tmp").Delete
    If wbCredit.Sheets.Count > 1 Then wbCredit.Sheets("_tmp").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    ' Count real sheets: 0 if only _tmp remains = empty workbook
    Dim cashSheets   As Long
    Dim creditSheets As Long
    cashSheets   = IIf(wbCash.Sheets.Count = 1   And wbCash.Sheets(1).Name   = "_tmp", 0, wbCash.Sheets.Count)
    creditSheets = IIf(wbCredit.Sheets.Count = 1 And wbCredit.Sheets(1).Name = "_tmp", 0, wbCredit.Sheets.Count)

    Application.DisplayAlerts = False

    If cashSheets > 0 Then
        wbCash.Sheets(1).Activate
        wbCash.SaveAs fileName:=cashPath, FileFormat:=xlOpenXMLWorkbook
    Else
        wbCash.Close SaveChanges:=False
        cashPath = "(no cash bills found — file not created)"
    End If

    If creditSheets > 0 Then
        wbCredit.Sheets(1).Activate
        wbCredit.SaveAs fileName:=creditPath, FileFormat:=xlOpenXMLWorkbook
    Else
        wbCredit.Close SaveChanges:=False
        creditPath = "(no credit bills found — file not created)"
    End If

    Application.DisplayAlerts = True

    ThisWorkbook.Activate

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Application.EnableEvents = True

    MsgBox "Done!" & vbNewLine & vbNewLine & _
           "Cash:   " & cashPath & vbNewLine & _
           "Credit: " & creditPath, _
           vbInformation, "Cash / Credit Workbooks"

End Sub

' =====================================================
' BORSE SHEET ORDER ENFORCER
' Moves all output sheets to the correct left-to-right
' position after creation, regardless of insertion order.
' Unknown sheets (e.g. _tmp) float to the end.
' =====================================================
' =====================================================
' AUNDH SHEET ORDER ENFORCER
' Left-to-right: Phys.CrossVisits, Phys.Primary, Builtup Consultations,
'   Consultations, Phys Procedures, Builtup Daily, Builtup Anaesthetists,
'   Builtup Procedures, Builtup Asst. Surgeons, Builtup Surgeons,
'   Equipment, 2D Echo, IPD Radio, FinalClean, source sheets
' =====================================================
Private Sub ArrangeAundhSheets(wb As Workbook, isCash As Boolean)
    Dim isThisWb As Boolean: isThisWb = (wb.Name = ThisWorkbook.Name)
    Dim orderV As Variant

    If isThisWb Then
        orderV = Array( _
            SHEET_PHYS_CROSSVISITS, SHEET_PHYS_PRIMARY, SHEET_BLDUP_CONSULT, SHEET_CONSULTATIONS, _
            SHEET_PHYS_PROC, _
            SHEET_DAILY_VISIT, SHEET_BLDUP_ANA, SHEET_BLDUP_PROC, SHEET_BLDUP_ASST, SHEET_BLDUP_SURGEONS, _
            SHEET_EQUIPMENT, SHEET_2D_ECHO, SHEET_IPD_RADIO, _
            SHEET_FINALCLEAN, "DSD", "Breakup", "IP Bill", "Custom")
    Else
        orderV = Array( _
            SHEET_PHYS_CROSSVISITS, SHEET_PHYS_PRIMARY, SHEET_BLDUP_CONSULT, SHEET_CONSULTATIONS, _
            SHEET_PHYS_PROC, _
            SHEET_DAILY_VISIT, SHEET_BLDUP_ANA, SHEET_BLDUP_PROC, SHEET_BLDUP_ASST, SHEET_BLDUP_SURGEONS, _
            SHEET_EQUIPMENT, SHEET_2D_ECHO, SHEET_IPD_RADIO)
    End If

    Dim i As Long, ws As Worksheet, prevWs As Worksheet
    Set prevWs = Nothing
    For i = 0 To UBound(orderV)
        Set ws = Nothing
        On Error Resume Next
        Set ws = wb.Sheets(CStr(orderV(i)))
        On Error GoTo 0
        If Not ws Is Nothing Then
            If prevWs Is Nothing Then
                ws.Move Before:=wb.Sheets(1)
            Else
                ws.Move After:=prevWs
            End If
            Set prevWs = ws
        End If
    Next i
End Sub

Private Sub ArrangeBorseSheets(wb As Workbook, isCash As Boolean)
    Dim orderV As Variant
    Dim isThisWb As Boolean: isThisWb = (wb.Name = ThisWorkbook.Name)

    If isThisWb Then
        ' CreateAllSheets context — ThisWorkbook has permanent data sheets and FinalClean
        orderV = Array(SHEET_CASUALTY, SHEET_IVF, _
                       SHEET_PHYS_PRIMARY, SHEET_PHYS_CROSSVISITS, SHEET_PHYS_PROC, _
                       SHEET_PKG_SURGEONS, SHEET_PKG_MTP, SHEET_PKG_PROC, _
                       SHEET_BLDUP_ANA, SHEET_BLDUP_PROC, SHEET_BLDUP_CONSULT, _
                       SHEET_BLDUP_ASST, SHEET_BLDUP_SURGEONS, _
                       SHEET_EQUIPMENT, SHEET_IPD_RADIO, _
                       SHEET_FINALCLEAN, "DSD", "Breakup", "IP Bill", "Custom")
    ElseIf isCash Then
        ' Separate cash workbook — includes EDBills, no FinalClean
        orderV = Array(SHEET_CASUALTY, SHEET_IVF, _
                       SHEET_PHYS_PRIMARY, SHEET_PHYS_CROSSVISITS, SHEET_PHYS_PROC, _
                       SHEET_PKG_SURGEONS, SHEET_PKG_MTP, SHEET_PKG_PROC, _
                       SHEET_BLDUP_ANA, SHEET_BLDUP_PROC, SHEET_BLDUP_CONSULT, _
                       SHEET_BLDUP_ASST, SHEET_BLDUP_SURGEONS, _
                       SHEET_EQUIPMENT, SHEET_IPD_RADIO)
    Else
        ' Separate credit workbook — no EDBills, no FinalClean
        orderV = Array(SHEET_IVF, _
                       SHEET_PHYS_PRIMARY, SHEET_PHYS_CROSSVISITS, SHEET_PHYS_PROC, _
                       SHEET_PKG_SURGEONS, SHEET_PKG_MTP, SHEET_PKG_PROC, _
                       SHEET_BLDUP_ANA, SHEET_BLDUP_PROC, SHEET_BLDUP_CONSULT, _
                       SHEET_BLDUP_ASST, SHEET_BLDUP_SURGEONS, _
                       SHEET_EQUIPMENT, SHEET_IPD_RADIO)
    End If

    Dim i As Long
    Dim ws As Worksheet, prevWs As Worksheet
    Set prevWs = Nothing

    For i = 0 To UBound(orderV)
        Set ws = Nothing
        On Error Resume Next
        Set ws = wb.Sheets(CStr(orderV(i)))
        On Error GoTo 0
        If Not ws Is Nothing Then
            If prevWs Is Nothing Then
                ws.Move Before:=wb.Sheets(1)
            Else
                ws.Move After:=prevWs
            End If
            Set prevWs = ws
        End If
    Next i
End Sub
