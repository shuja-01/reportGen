Attribute VB_Name = "modHttpJson"
Option Explicit

' =============================================================================
' modHttpJson — Resilient HTTP Client (WinHTTP 5.1) + Safe JSON Helpers
' Handles corporate SSL, X-Atlassian-Token, HTTP 429 Retry-After backoff,
' and zero-dependency JSON extraction for Jira & Zephyr responses.
' =============================================================================

Public Function EscapeJsonString(ByVal rawText As String) As String
    Dim s As String
    s = rawText
    s = Replace$(s, "\", "\\")
    s = Replace$(s, """", "\""")
    s = Replace$(s, vbCrLf, "\n")
    s = Replace$(s, vbCr, "\n")
    s = Replace$(s, vbLf, "\n")
    s = Replace$(s, vbTab, "\t")
    EscapeJsonString = s
End Function

' -----------------------------------------------------------------------------
' Execute JSON HTTP request (GET / POST / PUT) with automatic 429 retry backoff
' -----------------------------------------------------------------------------
Public Function HttpJsonRequest( _
    ByVal httpMethod As String, _
    ByVal requestUrl As String, _
    ByVal jsonBody As String, _
    ByRef responseText As String, _
    Optional ByVal maxRetries As Long = 4 _
) As Long
    On Error GoTo ErrHandler

    Dim http As Object
    Dim attempt As Long
    Dim statusCode As Long
    Dim retryAfter As String
    Dim waitSec As Double
    Dim paceSec As Double

    responseText = ""
    HttpJsonRequest = 0
    paceSec = GetConfigNumber(CFG_PACE_SECONDS, 1)

    For attempt = 1 To maxRetries
        If gStopRequested Then
            HttpJsonRequest = -1
            Exit Function
        End If

        Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
        ' Timeouts: Resolve 15s, Connect 20s, Send 60s, Receive 120s
        http.SetTimeouts 15000, 20000, 60000, 120000
        http.Open UCase$(httpMethod), requestUrl, False
        http.SetRequestHeader "Authorization", BuildAuthHeaderValue()
        http.SetRequestHeader "Accept", "application/json"
        http.SetRequestHeader "X-Atlassian-Token", "nocheck"
        If Len(jsonBody) > 0 Then
            http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
        End If

        If paceSec > 0 Then PauseSeconds paceSec

        If Len(jsonBody) > 0 Then
            http.Send jsonBody
        Else
            http.Send
        End If

        statusCode = http.Status
        responseText = http.ResponseText
        HttpJsonRequest = statusCode

        If statusCode = 200 Or statusCode = 201 Or statusCode = 204 Then
            Set http = Nothing
            Exit Function
        End If

        If statusCode = 429 Or InStr(1, responseText, "Rate limit exceeded", vbTextCompare) > 0 Then
            waitSec = 15 * attempt
            On Error Resume Next
            retryAfter = http.GetResponseHeader("Retry-After")
            On Error GoTo ErrHandler
            If IsNumeric(retryAfter) Then
                If CDbl(retryAfter) > 0 Then waitSec = CDbl(retryAfter) + 1
            End If
            If waitSec > 60 Then waitSec = 60

            Application.StatusBar = "Rate limited (HTTP 429). Waiting " & CLng(waitSec) & "s (retry " & attempt & "/" & maxRetries & ")..."
            WriteRunLog "HTTP", "WARN", "HTTP 429 on " & requestUrl & " — waiting " & CLng(waitSec) & "s (attempt " & attempt & ")"
            Set http = Nothing
            PauseSeconds waitSec
        Else
            Set http = Nothing
            Exit Function
        End If
    Next attempt
    Exit Function

ErrHandler:
    responseText = "HTTP Client Error " & Err.Number & ": " & Err.Description
    HttpJsonRequest = 0
    Set http = Nothing
End Function

' -----------------------------------------------------------------------------
' Extract a JSON string value for `"fieldName":"value"` starting from startPos
' Handles escaped quotes (\") safely.
' -----------------------------------------------------------------------------
Public Function ExtractJsonString( _
    ByVal jsonText As String, _
    ByVal fieldName As String, _
    Optional ByVal startPos As Long = 1 _
) As String
    Dim keyToken As String
    Dim keyPos As Long
    Dim colonPos As Long
    Dim p As Long
    Dim ch As String
    Dim prevEsc As Boolean
    Dim outVal As String

    keyToken = """" & fieldName & """"
    keyPos = InStr(startPos, jsonText, keyToken, vbTextCompare)
    If keyPos = 0 Then Exit Function

    colonPos = InStr(keyPos + Len(keyToken), jsonText, ":")
    If colonPos = 0 Then Exit Function

    p = colonPos + 1
    Do While p <= Len(jsonText) And (Mid$(jsonText, p, 1) = " " Or Mid$(jsonText, p, 1) = vbTab)
        p = p + 1
    Loop
    If p > Len(jsonText) Or Mid$(jsonText, p, 1) <> """" Then Exit Function

    p = p + 1
    prevEsc = False
    Do While p <= Len(jsonText)
        ch = Mid$(jsonText, p, 1)
        If ch = """" And Not prevEsc Then Exit Do
        If ch = "\" And Not prevEsc Then
            prevEsc = True
        Else
            If prevEsc Then
                Select Case ch
                    Case "n": outVal = outVal & " "
                    Case "r": ' ignore
                    Case "t": outVal = outVal & " "
                    Case Else: outVal = outVal & ch
                End Select
                prevEsc = False
            Else
                outVal = outVal & ch
            End If
        End If
        p = p + 1
    Loop

    ExtractJsonString = outVal
End Function

' -----------------------------------------------------------------------------
' Extract a JSON number value (quoted or unquoted, supports negative IDs like -1)
' -----------------------------------------------------------------------------
Public Function ExtractJsonNumber( _
    ByVal jsonText As String, _
    ByVal fieldName As String, _
    Optional ByVal startPos As Long = 1 _
) As String
    Dim keyToken As String
    Dim keyPos As Long
    Dim colonPos As Long
    Dim p As Long
    Dim endPos As Long

    keyToken = """" & fieldName & """"
    keyPos = InStr(startPos, jsonText, keyToken, vbTextCompare)
    If keyPos = 0 Then Exit Function

    colonPos = InStr(keyPos + Len(keyToken), jsonText, ":")
    If colonPos = 0 Then Exit Function

    p = colonPos + 1
    Do While p <= Len(jsonText) And (Mid$(jsonText, p, 1) = " " Or Mid$(jsonText, p, 1) = """")
        p = p + 1
    Loop

    endPos = p
    If endPos <= Len(jsonText) And Mid$(jsonText, endPos, 1) = "-" Then endPos = endPos + 1
    Do While endPos <= Len(jsonText) And Mid$(jsonText, endPos, 1) Like "#"
        endPos = endPos + 1
    Loop

    If endPos > p Then
        ExtractJsonNumber = Mid$(jsonText, p, endPos - p)
    End If
End Function

' -----------------------------------------------------------------------------
' Read binary file into Byte array via ADODB.Stream
' -----------------------------------------------------------------------------
Public Function ReadFileBytes(ByVal filePath As String) As Byte()
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1 ' adTypeBinary
    stm.Open
    stm.LoadFromFile filePath
    ReadFileBytes = stm.Read
    stm.Close
    Set stm = Nothing
End Function
