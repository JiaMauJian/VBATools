Attribute VB_Name = "VBATools"
Option Explicit

' ============================================================
' VBA Module Export / Import Tool
' Export: VBE (Big5) -> UTF-8 stored in src/
' Import: UTF-8 from src/ -> temp Big5 -> VBE -> delete temp
' ============================================================

Private Const SRC_FOLDER As String = "src"

Sub ExportAllModules()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    If wb Is Nothing Then
        MsgBox "No active workbook. Click the target workbook window first.", vbExclamation
        Exit Sub
    End If

    If wb.Path = "" Then
        MsgBox "Please save the workbook before exporting.", vbExclamation
        Exit Sub
    End If

    If wb Is ThisWorkbook Then
        If MsgBox("You are about to export the tool workbook itself (" & wb.Name & "). Continue?", _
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
    Dim filePath As String
    Dim count As Long
    count = 0

    For Each comp In wb.VBProject.VBComponents
        ext = GetExtension(comp.Type)
        If ext <> "" Then
            filePath = exportPath & comp.Name & ext
            On Error Resume Next
            comp.Export filePath
            If Err.Number = 0 Then
                ConvertFileToUTF8 filePath
                count = count + 1
            End If
            On Error GoTo 0
        End If
    Next comp

    MsgBox "Exported " & count & " module(s) (UTF-8) to:" & vbCrLf & exportPath, vbInformation
End Sub

Sub ImportAllModules()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    If wb Is Nothing Then
        MsgBox "No active workbook. Click the target workbook window first.", vbExclamation
        Exit Sub
    End If

    If wb.Path = "" Then
        MsgBox "Please save the workbook first.", vbExclamation
        Exit Sub
    End If

    If wb Is ThisWorkbook Then
        If MsgBox("You are about to import into the tool workbook itself (" & wb.Name & "). Continue?", _
                  vbQuestion + vbYesNo) = vbNo Then Exit Sub
    End If

    Dim importPath As String
    importPath = wb.Path & "\" & SRC_FOLDER & "\"

    If Dir(importPath, vbDirectory) = "" Then
        MsgBox "src folder not found: " & importPath, vbExclamation
        Exit Sub
    End If

    If MsgBox("Import all modules from:" & vbCrLf & importPath & vbCrLf & _
              "Existing modules with the same name will be overwritten. Continue?", _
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
                Dim tempPath As String
                tempPath = CreateTempBig5(fullPath)
                RemoveModuleIfExists wb, compName
                wb.VBProject.VBComponents.Import tempPath
                Kill tempPath
            End If
            count = count + 1
        End If
        fileName = Dir
    Loop

    MsgBox "Imported " & count & " module(s).", vbInformation
End Sub

Sub ImportSelectedModule()
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    If wb Is Nothing Then
        MsgBox "No active workbook. Click the target workbook window first.", vbExclamation
        Exit Sub
    End If

    If wb.Path = "" Then
        MsgBox "Please save the workbook first.", vbExclamation
        Exit Sub
    End If

    Dim initDir As String
    initDir = wb.Path & "\" & SRC_FOLDER & "\"
    If Dir(initDir, vbDirectory) = "" Then initDir = wb.Path & "\"

    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select module to import"
        .Filters.Clear
        .Filters.Add "VBA Modules", "*.bas;*.cls;*.frm"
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
        Dim tempPath As String
        tempPath = CreateTempBig5(filePath)
        RemoveModuleIfExists wb, compName
        wb.VBProject.VBComponents.Import tempPath
        Kill tempPath
    End If

    MsgBox "Imported: " & fileName, vbInformation
End Sub

' ============================================================
' Encoding helpers (ADODB.Stream)
' ============================================================

Private Sub ConvertFileToUTF8(filePath As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")

    st.Open
    st.Type = 2
    st.Charset = "Big5"
    st.LoadFromFile filePath
    Dim content As String
    content = st.ReadText
    st.Close

    st.Open
    st.Type = 2
    st.Charset = "UTF-8"
    st.WriteText content
    st.SaveToFile filePath, 2
    st.Close
End Sub

Private Function CreateTempBig5(srcPath As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")

    st.Open
    st.Type = 2
    st.Charset = "UTF-8"
    st.LoadFromFile srcPath
    Dim content As String
    content = st.ReadText
    st.Close

    Dim tempPath As String
    tempPath = Environ("TEMP") & "\_vbatools_" & Mid(srcPath, InStrRev(srcPath, "\") + 1)

    st.Open
    st.Type = 2
    st.Charset = "Big5"
    st.WriteText content
    st.SaveToFile tempPath, 2
    st.Close

    CreateTempBig5 = tempPath
End Function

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

    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Open
    st.Type = 2
    st.Charset = "UTF-8"
    st.LoadFromFile filePath
    Dim allContent As String
    allContent = st.ReadText
    st.Close

    allContent = Replace(allContent, Chr(13) & Chr(10), Chr(10))
    allContent = Replace(allContent, Chr(13), Chr(10))
    Dim lines() As String
    lines = Split(allContent, Chr(10))

    Dim fileContent As String
    Dim inHeader As Boolean
    inHeader = True
    Dim i As Long

    For i = 0 To UBound(lines)
        Dim line As String
        line = lines(i)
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
    Next i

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
