Attribute VB_Name = "VBATools"
Option Explicit

' ============================================================
' VBA Module Export / Import Tool
' Before use: Trust Center -> Macro Settings ->
'   check "Trust access to the VBA project object model"
' ============================================================

Private Const SRC_FOLDER As String = "src"

Sub ExportAllModules()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    If wb Is Nothing Then
        MsgBox "沒有作用中的活頁簿，請先點選要匯出的活頁簿視窗。", vbExclamation
        Exit Sub
    End If

    If wb.Path = "" Then
        MsgBox "請先儲存活頁簿，再執行匯出。", vbExclamation
        Exit Sub
    End If

    If wb Is ThisWorkbook Then
        If MsgBox("你正要匯出工具活頁簿本身（" & wb.Name & "），確定嗎？", _
                  vbQuestion + vbYesNo) = vbNo Then Exit Sub
    End If

    Dim exportPath As String
    exportPath = wb.Path & "\" & SRC_FOLDER & "\"

    If Dir(exportPath, vbDirectory) = "" Then
        MkDir exportPath
    Else
        CleanFolder exportPath
    End If

    Dim comp As Object
    Dim ext As String
    Dim count As Long
    count = 0

    For Each comp In wb.VBProject.VBComponents
        ext = GetExtension(comp.Type)
        If ext <> "" Then
            On Error Resume Next
            comp.Export exportPath & comp.Name & ext
            If Err.Number = 0 Then count = count + 1
            On Error GoTo 0
        End If
    Next comp

    MsgBox "已匯出 " & count & " 個模組到：" & vbCrLf & exportPath, vbInformation
End Sub

Sub ImportAllModules()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    If wb Is Nothing Then
        MsgBox "沒有作用中的活頁簿，請先點選要匯入的活頁簿視窗。", vbExclamation
        Exit Sub
    End If

    If wb.Path = "" Then
        MsgBox "請先儲存活頁簿。", vbExclamation
        Exit Sub
    End If

    If wb Is ThisWorkbook Then
        If MsgBox("你正要匯入到工具活頁簿本身（" & wb.Name & "），確定嗎？", _
                  vbQuestion + vbYesNo) = vbNo Then Exit Sub
    End If

    Dim importPath As String
    importPath = wb.Path & "\" & SRC_FOLDER & "\"

    If Dir(importPath, vbDirectory) = "" Then
        MsgBox "找不到 src 資料夾：" & importPath, vbExclamation
        Exit Sub
    End If

    If MsgBox("即將從 " & importPath & " 匯入所有模組" & vbCrLf & _
              "現有同名模組會被覆蓋，繼續嗎？", _
              vbQuestion + vbYesNo) = vbNo Then Exit Sub

    Dim fileName As String
    Dim fullPath As String
    Dim compName As String
    Dim ext As String
    Dim count As Long
    count = 0

    fileName = Dir(importPath & "*.*")
    Do While fileName <> ""
        ext = LCase(Right(fileName, 4))
        If ext = ".bas" Or ext = ".cls" Or ext = ".frm" Then
            fullPath = importPath & fileName
            compName = Left(fileName, Len(fileName) - 4)

            If IsDocumentModule(wb, compName) Then
                ReplaceDocumentModule wb, compName, fullPath
            Else
                RemoveModuleIfExists wb, compName
                wb.VBProject.VBComponents.Import fullPath
            End If
            count = count + 1
        End If
        fileName = Dir
    Loop

    MsgBox "已匯入 " & count & " 個模組。", vbInformation
End Sub

' --- 用檔案選擇器挑單一模組匯入 ---
Sub ImportSelectedModule()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    If wb Is Nothing Then
        MsgBox "沒有作用中的活頁簿，請先點選要匯入的活頁簿視窗。", vbExclamation
        Exit Sub
    End If

    If wb.Path = "" Then
        MsgBox "請先儲存活頁簿。", vbExclamation
        Exit Sub
    End If

    Dim initDir As String
    initDir = wb.Path & "\" & SRC_FOLDER & "\"
    If Dir(initDir, vbDirectory) = "" Then initDir = wb.Path & "\"

    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "選擇要匯入的模組"
        .Filters.Clear
        .Filters.Add "VBA 模組", "*.bas;*.cls;*.frm"
        .InitialFileName = initDir
        .AllowMultiSelect = False
        If .Show = False Then Exit Sub
    End With

    Dim filePath As String
    filePath = fd.SelectedItems(1)

    Dim fileName As String
    fileName = Mid(filePath, InStrRev(filePath, "\") + 1)
    Dim compName As String
    compName = Left(fileName, Len(fileName) - 4)

    If IsDocumentModule(wb, compName) Then
        ReplaceDocumentModule wb, compName, filePath
    Else
        RemoveModuleIfExists wb, compName
        wb.VBProject.VBComponents.Import filePath
    End If

    MsgBox "已匯入：" & fileName, vbInformation
End Sub

' ============================================================
' Helper Functions
' ============================================================

Private Function GetExtension(compType As Long) As String
    Select Case compType
        Case 1:   GetExtension = ".bas"
        Case 2:   GetExtension = ".cls"
        Case 3:   GetExtension = ".frm"
        Case 100: GetExtension = ".cls"
        Case Else: GetExtension = ""
    End Select
End Function

Private Function IsDocumentModule(wb As Workbook, compName As String) As Boolean
    On Error Resume Next
    Dim comp As Object
    Set comp = wb.VBProject.VBComponents(compName)
    If Not comp Is Nothing Then
        IsDocumentModule = (comp.Type = 100)
    End If
    On Error GoTo 0
End Function

Private Sub RemoveModuleIfExists(wb As Workbook, compName As String)
    On Error Resume Next
    Dim comp As Object
    Set comp = wb.VBProject.VBComponents(compName)
    If Not comp Is Nothing Then
        wb.VBProject.VBComponents.Remove comp
    End If
    On Error GoTo 0
End Sub

Private Sub ReplaceDocumentModule(wb As Workbook, compName As String, filePath As String)
    Dim comp As Object
    Set comp = wb.VBProject.VBComponents(compName)

    With comp.CodeModule
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
    End With

    Dim fileNum As Integer
    Dim fileContent As String
    Dim line As String
    Dim inHeader As Boolean
    inHeader = True

    fileNum = FreeFile
    Open filePath For Input As #fileNum
    Do While Not EOF(fileNum)
        Line Input #fileNum, line
        If inHeader Then
            If Left(line, 9) = "Attribute" Or Left(line, 7) = "VERSION" Or _
               Left(line, 5) = "BEGIN" Or Left(line, 3) = "END" Or _
               Left(line, 12) = "MultiUse" Or InStr(line, "= -1") > 0 Or _
               Trim(line) = "" Then
                ' skip header section
            Else
                inHeader = False
                fileContent = fileContent & line & vbCrLf
            End If
        Else
            fileContent = fileContent & line & vbCrLf
        End If
    Loop
    Close #fileNum

    If Len(fileContent) > 0 Then
        comp.CodeModule.AddFromString fileContent
    End If
End Sub

Private Sub CleanFolder(folderPath As String)
    Dim fileName As String
    Dim ext As String
    fileName = Dir(folderPath & "*.*")
    Do While fileName <> ""
        ext = LCase(Right(fileName, 4))
        If ext = ".bas" Or ext = ".cls" Or ext = ".frm" Or ext = ".frx" Then
            Kill folderPath & fileName
        End If
        fileName = Dir
    Loop
End Sub

