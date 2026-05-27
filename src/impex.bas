Attribute VB_Name = "impex"
Option Explicit

' =====================================================
' IMPORT/EXPORT MODULE (impex.bas)
' =====================================================
' Module import and export utilities for bulk operations.
' Always preserved when deleting all other modules.
'
' Functions:
'   DeleteAllModulesExceptImpex() — Delete all 9 modules, keep impex.bas
'   ImportAllModules() — Multi-select import of all 9 .bas files
' =====================================================

Sub DeleteAllModulesExceptImpex()
    Dim result As VbMsgBoxResult
    result = MsgBox("Delete all modules except impex.bas and UI.bas? (UI can be manually removed later)", vbYesNo + vbQuestion, "Delete All Modules")
    If result <> vbYes Then Exit Sub

    Dim vbProj As Object
    On Error Resume Next
    Set vbProj = ThisWorkbook.VBProject
    On Error GoTo 0
    If vbProj Is Nothing Then
        MsgBox "Unable to access VB Project. Check Trust Center settings (File > Options > Trust Center > Trust Center Settings > Macro Settings).", vbCritical, "Error"
        Exit Sub
    End If

    Dim comp As Object
    Dim compName As String
    Dim modulesToDelete As Collection
    Set modulesToDelete = New Collection

    ' List modules to delete (all except impex and UI)
    On Error Resume Next
    For Each comp In vbProj.VBComponents
        compName = comp.Name
        If compName <> "impex" And compName <> "UI" And compName <> "ThisWorkbook" Then
            modulesToDelete.Add compName
        End If
    Next comp
    On Error GoTo 0

    ' Delete collected modules
    Application.DisplayAlerts = False
    On Error Resume Next
    Dim i As Long
    For i = 1 To modulesToDelete.Count
        vbProj.VBComponents.Remove vbProj.VBComponents(modulesToDelete(i))
    Next i
    On Error GoTo 0
    Application.DisplayAlerts = True

    MsgBox "All modules deleted successfully. impex.bas and UI.bas preserved.", vbInformation, "Modules Deleted"
End Sub

Sub ImportAllModules()
    Dim filePaths As Variant
    Dim filePath As String
    Dim vbProj As Object
    Dim successCount As Long, failCount As Long
    Dim failedFiles As String

    ' Get file selection dialog
    filePaths = Application.GetOpenFilename(FileFilter:="VBA Module (*.bas),*.bas", MultiSelect:=True)
    If VarType(filePaths) = vbBoolean Then
        MsgBox "No files selected.", vbInformation, "Import Cancelled"
        Exit Sub
    End If

    On Error Resume Next
    Set vbProj = ThisWorkbook.VBProject
    On Error GoTo 0
    If vbProj Is Nothing Then
        MsgBox "Unable to access VB Project. Check Trust Center settings (File > Options > Trust Center > Trust Center Settings > Macro Settings).", vbCritical, "Error"
        Exit Sub
    End If

    successCount = 0
    failCount = 0
    failedFiles = ""

    ' Import each file
    Dim idx As Long
    For idx = LBound(filePaths) To UBound(filePaths)
        filePath = CStr(filePaths(idx))
        If Right(filePath, 4) = ".bas" Or Right(filePath, 4) = ".cls" Then
            On Error Resume Next
            vbProj.VBComponents.Import filePath
            If Err.Number = 0 Then
                successCount = successCount + 1
            Else
                failCount = failCount + 1
                failedFiles = failedFiles & vbCrLf & "  " & Dir(filePath)
            End If
            On Error GoTo 0
        Else
            failCount = failCount + 1
            failedFiles = failedFiles & vbCrLf & "  " & Dir(filePath) & " (invalid extension)"
        End If
    Next idx

    Dim msg As String
    msg = "Import complete:" & vbCrLf & "Successful: " & successCount & vbCrLf & "Failed: " & failCount
    If failCount > 0 Then msg = msg & vbCrLf & vbCrLf & "Failed files:" & failedFiles
    MsgBox msg, IIf(failCount = 0, vbInformation, vbExclamation), "Import Summary"
End Sub
