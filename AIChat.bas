Attribute VB_Name = "AIChat"
Option Explicit

' ============================================================
' AI Chat - Claude API + VBA UserForm
' Setup:
'   1. Import AIChat.bas into VBATools.xlsm via VBE File > Import
'   2. Run BootstrapAIChat  (creates frmAIChat form)
'   3. Save the workbook
'   4. Run ShowAIChat
' ============================================================

Private Const MODEL      As String = "claude-sonnet-4-6"
Private Const API_URL    As String = "https://api.anthropic.com/v1/messages"
Private Const MAX_TOKENS As Long = 4096

Private gApiKey   As String
Private gMessages As Collection
Public  gChatForm As Object

' ── Entry points ────────────────────────────────────────────

Sub ShowAIChat()
    If gMessages Is Nothing Then Set gMessages = New Collection
    EnsureFormExists

    On Error Resume Next
    If gChatForm Is Nothing Then
        Set gChatForm = UserForms.Add("frmAIChat")
    End If
    If Err.Number <> 0 Then
        MsgBox "frmAIChat not found." & vbCrLf & _
               "Run BootstrapAIChat first, save, then retry.", vbExclamation
        On Error GoTo 0
        Exit Sub
    End If
    On Error GoTo 0

    gChatForm.Show False   ' vbModeless - does not block VBE
End Sub

Sub BootstrapAIChat()
    Dim proj As Object
    Set proj = ThisWorkbook.VBProject

    Dim comp As Object
    For Each comp In proj.VBComponents
        If comp.Name = "frmAIChat" Then
            If MsgBox("frmAIChat already exists. Rebuild?", vbQuestion + vbYesNo) = vbNo Then Exit Sub
            proj.VBComponents.Remove comp
            Exit For
        End If
    Next comp

    Set comp = proj.VBComponents.Add(3)   ' 3 = vbext_ct_MSForm
    comp.Name = "frmAIChat"

    Dim f As Object
    Set f = comp.Designer
    f.Caption = "AI Chat"
    f.Width = 432
    f.Height = 558
    f.StartUpPosition = 0

    Dim c As Object

    Set c = f.Controls.Add("Forms.TextBox.1", "txtHistory", True)
    c.Left = 6:   c.Top = 6:    c.Width = 408: c.Height = 306
    c.MultiLine = True:  c.ScrollBars = 2:  c.Locked = True:  c.WordWrap = True

    Set c = f.Controls.Add("Forms.CommandButton.1", "cmdLoadModule", True)
    c.Left = 6:   c.Top = 318:  c.Width = 114: c.Height = 24:  c.Caption = "Load Module"

    Set c = f.Controls.Add("Forms.CommandButton.1", "cmdClear", True)
    c.Left = 126: c.Top = 318:  c.Width = 72:  c.Height = 24:  c.Caption = "Clear Chat"

    Set c = f.Controls.Add("Forms.CommandButton.1", "cmdApiKey", True)
    c.Left = 204: c.Top = 318:  c.Width = 90:  c.Height = 24:  c.Caption = "API Key"

    Set c = f.Controls.Add("Forms.Label.1", "lblStatus", True)
    c.Left = 6:   c.Top = 348:  c.Width = 408: c.Height = 15:  c.Caption = "Ready"

    Set c = f.Controls.Add("Forms.TextBox.1", "txtInput", True)
    c.Left = 6:   c.Top = 369:  c.Width = 408: c.Height = 72
    c.MultiLine = True:  c.WordWrap = True

    Set c = f.Controls.Add("Forms.CommandButton.1", "cmdSend", True)
    c.Left = 300: c.Top = 447:  c.Width = 114: c.Height = 30:  c.Caption = "Send (Ctrl+Enter)"

    comp.CodeModule.AddFromString BuildFormCode()

    MsgBox "frmAIChat created!" & vbCrLf & "Save the workbook then run ShowAIChat.", vbInformation
End Sub

' ── Called from form events ──────────────────────────────────

Public Sub SendMessage(frm As Object, userMsg As String)
    If Not EnsureApiKey() Then Exit Sub
    AddMsg "user", userMsg
    AppendHist frm, "You: " & userMsg & vbCrLf & vbCrLf
    frm.lblStatus.Caption = "Thinking..."
    DoEvents

    Dim resp As String
    resp = CallAPI()

    If Left(resp, 7) = "[ERROR]" Then
        AppendHist frm, "Error: " & Mid(resp, 8) & vbCrLf & vbCrLf
        RemoveLast
    Else
        AddMsg "assistant", resp
        AppendHist frm, "AI: " & resp & vbCrLf & String(48, "-") & vbCrLf & vbCrLf
    End If
End Sub

Public Sub LoadCurrentModule(frm As Object)
    If Not EnsureApiKey() Then Exit Sub

    On Error Resume Next
    Dim cm As Object
    Set cm = Application.VBE.ActiveCodePane.CodeModule
    On Error GoTo 0

    If cm Is Nothing Then
        MsgBox "Please click on a module in the VBE first.", vbExclamation
        Exit Sub
    End If

    Dim modName   As String: modName   = cm.Name
    Dim lineCount As Long:   lineCount = cm.CountOfLines
    Dim code      As String: code      = cm.Lines(1, lineCount)

    Dim ctx As String
    ctx = "Here is my current VBA module (" & modName & "):" & vbCrLf & _
          "```vba" & vbCrLf & code & vbCrLf & "```" & vbCrLf & _
          "Please confirm you have read it and wait for my question."

    AddMsg "user", ctx
    AppendHist frm, "(Module loaded: " & modName & ", " & lineCount & " lines)" & vbCrLf & vbCrLf
    frm.lblStatus.Caption = "AI reading..."
    DoEvents

    Dim resp As String
    resp = CallAPI()

    If Left(resp, 7) = "[ERROR]" Then
        AppendHist frm, "Error: " & Mid(resp, 8) & vbCrLf & vbCrLf
        RemoveLast
    Else
        AddMsg "assistant", resp
        AppendHist frm, "AI: " & resp & vbCrLf & String(48, "-") & vbCrLf & vbCrLf
    End If
End Sub

Public Sub ClearChat(frm As Object)
    Set gMessages = New Collection
    frm.txtHistory.Text = ""
    frm.lblStatus.Caption = "Cleared"
End Sub

Public Sub SetApiKey()
    Dim k As String
    k = InputBox("Enter Anthropic API Key:" & vbCrLf & _
                 "(Stored in memory only, never written to file)", "API Key", gApiKey)
    If Len(Trim(k)) > 0 Then gApiKey = Trim(k)
End Sub

' ── Private helpers ──────────────────────────────────────────

Private Function EnsureApiKey() As Boolean
    If Len(Trim(gApiKey)) = 0 Then SetApiKey
    EnsureApiKey = (Len(Trim(gApiKey)) > 0)
End Function

Private Sub EnsureFormExists()
    Dim comp As Object
    For Each comp In ThisWorkbook.VBProject.VBComponents
        If comp.Name = "frmAIChat" Then Exit Sub
    Next comp
    BootstrapAIChat
End Sub

Private Sub AddMsg(role As String, content As String)
    If gMessages Is Nothing Then Set gMessages = New Collection
    gMessages.Add role & Chr(0) & content
End Sub

Private Sub RemoveLast()
    If Not gMessages Is Nothing Then
        If gMessages.Count > 0 Then gMessages.Remove gMessages.Count
    End If
End Sub

Private Sub AppendHist(frm As Object, txt As String)
    frm.txtHistory.Text = frm.txtHistory.Text & txt
    frm.txtHistory.SelStart = Len(frm.txtHistory.Text)
End Sub

' ── Claude API ───────────────────────────────────────────────

Private Function CallAPI() As String
    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP")

    On Error GoTo errHandler
    http.Open "POST", API_URL, False
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "x-api-key", gApiKey
    http.setRequestHeader "anthropic-version", "2023-06-01"
    http.send BuildJSON()

    If http.Status = 200 Then
        CallAPI = ParseResp(http.responseText)
    Else
        CallAPI = "[ERROR]HTTP " & http.Status & " - " & Left(http.responseText, 300)
    End If
    Exit Function
errHandler:
    CallAPI = "[ERROR]" & Err.Description
End Function

Private Function BuildJSON() As String
    Dim msgs As String
    Dim i As Long
    Dim parts() As String

    For i = 1 To gMessages.Count
        parts = Split(gMessages(i), Chr(0))
        If Len(msgs) > 0 Then msgs = msgs & ","
        msgs = msgs & "{""role"":""" & parts(0) & """,""content"":""" & EscJSON(parts(1)) & """}"
    Next i

    BuildJSON = "{" & _
        """model"":""" & MODEL & """," & _
        """max_tokens"":" & MAX_TOKENS & "," & _
        """system"":""You are a professional VBA programming assistant. Reply in Traditional Chinese. Wrap code in ```vba blocks.""" & """," & _
        """messages"":[" & msgs & "]}"
End Function

Private Function ParseResp(json As String) As String
    Dim tag As String: tag = """text"":"""
    Dim pos As Long:   pos = InStr(json, tag)
    If pos = 0 Then
        ParseResp = "[ERROR]Cannot parse response: " & Left(json, 200)
        Exit Function
    End If
    pos = pos + Len(tag)

    Dim result As String
    Dim ch As String
    Dim i As Long
    For i = pos To Len(json)
        ch = Mid(json, i, 1)
        If ch = "\" Then
            i = i + 1
            Dim nx As String: nx = Mid(json, i, 1)
            Select Case nx
                Case "n":  result = result & vbLf
                Case "r":  result = result & vbCr
                Case "t":  result = result & vbTab
                Case "u":
                    result = result & ChrW(CLng("&H" & Mid(json, i + 1, 4)))
                    i = i + 4
                Case Else: result = result & nx
            End Select
        ElseIf ch = """" Then
            Exit For
        Else
            result = result & ch
        End If
    Next i

    ParseResp = result
End Function

Private Function EscJSON(s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, Chr(13) & Chr(10), "\n")
    s = Replace(s, Chr(13), "\n")
    s = Replace(s, Chr(10), "\n")
    s = Replace(s, Chr(9), "\t")
    EscJSON = s
End Function

' ── Form event code (injected by BootstrapAIChat) ────────────

Private Function BuildFormCode() As String
    BuildFormCode = _
        "Option Explicit" & vbCrLf & _
        "" & vbCrLf & _
        "Private Sub cmdSend_Click()" & vbCrLf & _
        "    Dim msg As String" & vbCrLf & _
        "    msg = Trim(Me.txtInput.Text)" & vbCrLf & _
        "    If Len(msg) = 0 Then Exit Sub" & vbCrLf & _
        "    Me.txtInput.Text = """"" & vbCrLf & _
        "    Me.cmdSend.Enabled = False" & vbCrLf & _
        "    AIChat.SendMessage Me, msg" & vbCrLf & _
        "    Me.cmdSend.Enabled = True" & vbCrLf & _
        "    Me.lblStatus.Caption = ""Ready""" & vbCrLf & _
        "End Sub" & vbCrLf & _
        "" & vbCrLf & _
        "Private Sub cmdLoadModule_Click()" & vbCrLf & _
        "    Me.cmdLoadModule.Enabled = False" & vbCrLf & _
        "    AIChat.LoadCurrentModule Me" & vbCrLf & _
        "    Me.cmdLoadModule.Enabled = True" & vbCrLf & _
        "    Me.lblStatus.Caption = ""Ready""" & vbCrLf & _
        "End Sub" & vbCrLf & _
        "" & vbCrLf & _
        "Private Sub cmdClear_Click()" & vbCrLf & _
        "    AIChat.ClearChat Me" & vbCrLf & _
        "End Sub" & vbCrLf & _
        "" & vbCrLf & _
        "Private Sub cmdApiKey_Click()" & vbCrLf & _
        "    AIChat.SetApiKey" & vbCrLf & _
        "End Sub" & vbCrLf & _
        "" & vbCrLf & _
        "Private Sub txtInput_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)" & vbCrLf & _
        "    If KeyCode = 13 And Shift = 2 Then cmdSend_Click  ' Ctrl+Enter to send" & vbCrLf & _
        "End Sub" & vbCrLf & _
        "" & vbCrLf & _
        "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)" & vbCrLf & _
        "    Set AIChat.gChatForm = Nothing" & vbCrLf & _
        "End Sub"
End Function
