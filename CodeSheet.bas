Attribute VB_Name = "CodeSheet"
Option Explicit

' CodeSheet - OmniRoute bridge for Excel (VBA, Windows desktop only).
' Endpoint is OpenAI-compatible: POST {BaseUrl}/chat/completions
' BaseUrl already includes /v1.

Private Const BASE_URL As String = "http://localhost:20128/v1"
Private Const DEFAULT_MODEL As String = "first"
Private Const TIMEOUT_MS As Long = 120000

' Either paste the key here or set an env var CODESHEET_API_KEY.
' Empty by default so the file is safe to commit; the add-in keeps its key in config.json.
Private Const API_KEY As String = ""

Public Function CodeSheetChat(ByVal promptText As String, _
                              Optional ByVal model As String = "", _
                              Optional ByVal systemPrompt As String = "") As String
    Dim key As String
    key = ResolveKey()
    If Len(key) = 0 Then
        CodeSheetChat = "[CodeSheet] no API key: set API_KEY in CodeSheet module or env CODESHEET_API_KEY"
        Exit Function
    End If

    If Len(model) = 0 Then model = DEFAULT_MODEL

    Dim body As String
    body = "{""model"":" & JsonStr(model) & ",""stream"":false,""messages"":["
    If Len(systemPrompt) > 0 Then
        body = body & "{""role"":""system"",""content"":" & JsonStr(systemPrompt) & "},"
    End If
    body = body & "{""role"":""user"",""content"":" & JsonStr(promptText) & "}]}"

    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    On Error GoTo NetErr

    http.SetTimeouts 15000, 15000, TIMEOUT_MS, TIMEOUT_MS
    http.Open "POST", BASE_URL & "/chat/completions", False
    http.SetRequestHeader "Content-Type", "application/json"
    http.SetRequestHeader "Authorization", "Bearer " & key
    http.SetRequestHeader "Accept", "application/json"
    http.Send EncodeUtf8(body)

    Dim code As Long
    code = http.Status

    If code <> 200 Then
        Dim errMsg As String
        errMsg = ExtractErrorMessage(http.ResponseText)
        If Len(errMsg) = 0 Then errMsg = http.ResponseText
        CodeSheetChat = "[CodeSheet] HTTP " & code & ": " & Left$(errMsg, 400)
        Exit Function
    End If

    Dim content As String
    content = ExtractContent(http.ResponseText)
    If Len(content) = 0 Then
        CodeSheetChat = "[CodeSheet] empty content in response: " & Left$(http.ResponseText, 400)
    Else
        CodeSheetChat = content
    End If
    Exit Function

NetErr:
    CodeSheetChat = "[CodeSheet] network error: " & Err.Description & " (is the gateway up at " & BASE_URL & "?)"
End Function

' Sheet formula: =AI("summarise this","You are terse.")
Public Function AI(ByVal promptText As String, Optional ByVal systemPrompt As String = "") As String
    AI = CodeSheetChat(CStr(promptText), "", systemPrompt)
End Function

' Batch runner: prompts in sourceRange, answers written to the column to its right.
' Far cheaper on recalcs than 50 cells each holding an AI() formula.
Public Sub CodeSheetFill(sourceRange As Range, Optional ByVal model As String = "", _
                         Optional ByVal systemPrompt As String = "")
    Dim cell As Range, total As Long, done As Long
    total = sourceRange.CountLarge

    Application.StatusBar = "CodeSheet: 0/" & total
    For Each cell In sourceRange.Cells
        If Len(Trim$(CStr(cell.Value2))) > 0 Then
            cell.Offset(0, 1).Value2 = CodeSheetChat(CStr(cell.Value2), model, systemPrompt)
        End If
        done = done + 1
        Application.StatusBar = "CodeSheet: " & done & "/" & total
        DoEvents
    Next cell
    Application.StatusBar = False
End Sub

' Quick connectivity probe, run from the Immediate window (Ctrl+G).
Public Sub CodeSheetPing()
    Debug.Print CodeSheetChat("Reply with exactly: pong", "", "You are a connectivity probe.")
End Sub

' ---------------------------------------------------------------------------

Private Function ResolveKey() As String
    If Len(API_KEY) > 0 Then
        ResolveKey = API_KEY
    ElseIf Len(Environ("CODESHEET_API_KEY")) > 0 Then
        ResolveKey = Environ("CODESHEET_API_KEY")
    Else
        ResolveKey = Environ("NINEROUTER_API_KEY")
    End If
End Function

Private Function EncodeUtf8(ByVal s As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2                 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText s
    stream.Position = 0
    stream.Type = 1                 ' adTypeBinary
    stream.Position = 3             ' drop UTF-8 BOM
    EncodeUtf8 = stream.Read
    stream.Close
End Function

Private Function JsonStr(ByVal s As String) As String
    Dim i As Long, ch As String, sb As String
    sb = """"
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case """" : sb = sb & "\"""
            Case "\"  : sb = sb & "\\"
            Case vbCr : sb = sb & "\r"
            Case vbLf : sb = sb & "\n"
            Case vbTab: sb = sb & "\t"
            Case Else
                If AscW(ch) < 32 Then
                    sb = sb & "\u" & Right$("000" & Hex$(AscW(ch)), 4)
                Else
                    sb = sb & ch
                End If
        End Select
    Next i
    JsonStr = sb & """"
End Function

' Pulls choices[0].message.content without a JSON library.
Private Function ExtractContent(ByVal json As String) As String
    Dim p As Long, q As Long, raw As String, i As Long, ch As String, esc As String
    p = InStr(1, json, """content"":", vbTextCompare)
    If p = 0 Then Exit Function
    p = p + Len("""content"":")
    Do While p <= Len(json) And Mid$(json, p, 1) = " " : p = p + 1 : Loop
    If Mid$(json, p, 1) <> """" Then Exit Function   ' null or non-string
    p = p + 1
    raw = ""
    i = p
    Do While i <= Len(json)
        ch = Mid$(json, i, 1)
        If ch = "\" Then
            esc = Mid$(json, i + 1, 1)
            Select Case esc
                Case "n" : raw = raw & vbLf : i = i + 2
                Case "r" : raw = raw & vbCr : i = i + 2
                Case "t" : raw = raw & vbTab : i = i + 2
                Case "b" : i = i + 2
                Case "f" : i = i + 2
                Case "u"
                    raw = raw & ChrW$(CLng("&H" & Mid$(json, i + 2, 4)))
                    i = i + 6
                Case Else
                    raw = raw & esc : i = i + 2
            End Select
        ElseIf ch = """" Then
            Exit Do
        Else
            raw = raw & ch : i = i + 1
        End If
    Loop
    ExtractContent = raw
End Function

Private Function ExtractErrorMessage(ByVal json As String) As String
    Dim p As Long
    p = InStr(1, json, """message"":", vbTextCompare)
    If p = 0 Then Exit Function
    p = p + Len("""message"":")
    Do While p <= Len(json) And Mid$(json, p, 1) = " " : p = p + 1 : Loop
    If Mid$(json, p, 1) <> """" Then Exit Function
    Dim q As Long
    q = InStr(p + 1, json, """")
    ExtractErrorMessage = Mid$(json, p + 1, q - p - 1)
End Function
