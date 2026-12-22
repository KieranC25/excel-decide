Attribute VB_Name = "DecideUDF"
Option Explicit
' DECIDE(state, question)                -> probability (0-1) that the answer is yes.
' DECIDE_CHOICE(state, question, options) -> the option that fits best, as text.
' DECIDE_SCORE(state, question, levels)   -> position on the scale; the first level is 0.
' options and levels: a comma-separated list, or a range with one per cell.
' Calls the local Decider for Mac API (127.0.0.1:8080) through the DecideHelper.scpt
' AppleScript helper. Decider for Mac must be running. Data stays on this Mac.
' Results are cached per exact (state, question, options), case-sensitive; errors are not cached.
' The cache holds at most CACHE_MAX entries; when full it is cleared and starts over.
' Module is named DecideUDF (not Decide) so it does not share the function's name.
' Mac-only.

#If Mac Then

Private Const MODEL_NAME As String = "pplx-decider-flash-v1.2"
Private Const CACHE_MAX As Long = 20000
Private Const MAX_OPTIONS As Long = 50
Private Const MAX_LEVELS As Long = 10     ' Decider's own limit
Private Const MAX_LIST_CHARS As Long = 8000 ' all options or levels together

Private mHead As Collection     ' hash key -> index of newest entry in chain
Private mState() As String
Private mQuest() As String
Private mVal() As Double
Private mNext() As Long
Private mCount As Long

Public Function DECIDE(state As Variant, question As Variant) As Variant
    Dim ss As String, qq As String, r As Variant, v As Double
    If Not ReadInputs(state, question, ss, qq, r) Then DECIDE = r: Exit Function
    If Ask(ss, "{""type"":""noul"",""instructions"":""" & JsonEsc(qq) & """}", "noul", 1, v, r) Then
        DECIDE = v
    Else
        DECIDE = r
    End If
End Function

Public Function DECIDE_CHOICE(state As Variant, question As Variant, options As Variant) As Variant
    Dim ss As String, qq As String, r As Variant, v As Double
    Dim items() As String, n As Long, i As Long, q As String
    If Not ReadInputs(state, question, ss, qq, r) Then DECIDE_CHOICE = r: Exit Function
    If Not ReadItems(options, MAX_OPTIONS, "options", items, n, r) Then DECIDE_CHOICE = r: Exit Function
    ' Options go out as o1, o2, ... with the label as the description, so the reply
    ' only ever holds an index and labels need no unescaping.
    q = "{""type"":""choice"",""instructions"":""" & JsonEsc(qq) & """,""criteria"":{"
    For i = 1 To n
        If i > 1 Then q = q & ","
        q = q & """o" & i & """:""" & JsonEsc(items(i)) & """"
    Next i
    If Ask(ss, q & "}}", "choice", n, v, r) Then
        DECIDE_CHOICE = items(CLng(v))
    Else
        DECIDE_CHOICE = r
    End If
End Function

Public Function DECIDE_SCORE(state As Variant, question As Variant, levels As Variant) As Variant
    Dim ss As String, qq As String, r As Variant, v As Double
    Dim items() As String, n As Long, i As Long, q As String
    If Not ReadInputs(state, question, ss, qq, r) Then DECIDE_SCORE = r: Exit Function
    If Not ReadItems(levels, MAX_LEVELS, "levels", items, n, r) Then DECIDE_SCORE = r: Exit Function
    q = "{""type"":""score"",""instructions"":""" & JsonEsc(qq) & """,""criteria"":["
    For i = 1 To n
        If i > 1 Then q = q & ","
        q = q & """" & JsonEsc(items(i)) & """"
    Next i
    If Ask(ss, q & "]}", "score", n - 1, v, r) Then
        DECIDE_SCORE = v
    Else
        DECIDE_SCORE = r
    End If
End Function

' Reads the text and the question. False = stop and return r (blank or #VALUE!).
Private Function ReadInputs(ByRef state As Variant, ByRef question As Variant, _
                            ByRef ss As String, ByRef qq As String, ByRef r As Variant) As Boolean
    Dim st As Long
    r = ""
    st = ToText(state, ss)
    If st = 2 Then r = CVErr(xlErrValue): Exit Function
    If st = 1 Then Exit Function
    st = ToText(question, qq)
    If st = 2 Then r = CVErr(xlErrValue): Exit Function
    If st = 1 Then Exit Function
    If IsBlankStr(ss) Or IsBlankStr(qq) Then Exit Function
    ReadInputs = True
End Function

' Reads options or levels into items(1 To n). One cell or a string is split on commas;
' a range of several cells gives one item per cell, so those may contain commas.
' Blank items are skipped. False = stop and return r.
Private Function ReadItems(ByRef arg As Variant, ByVal maxItems As Long, ByVal what As String, _
                           ByRef items() As String, ByRef n As Long, ByRef r As Variant) As Boolean
    Dim t As String, st As Long, i As Long, parts() As String, cel As Object, multi As Boolean
    ReDim items(1 To maxItems)
    n = 0
    If TypeName(arg) = "Range" Then multi = (arg.Cells.Count > 1)
    If multi Then
        If arg.Cells.Count > 1000 Then r = CVErr(xlErrValue): Exit Function
        For Each cel In arg.Cells
            t = ""
            st = ToText(cel, t)
            If st = 2 Then r = CVErr(xlErrValue): Exit Function
            If st = 0 Then
                If Not AddItem(t, maxItems, items, n) Then GoTo TooMany
            End If
        Next cel
    Else
        st = ToText(arg, t)
        If st = 2 Then r = CVErr(xlErrValue): Exit Function
        If st = 0 Then
            parts = Split(t, ",")
            For i = LBound(parts) To UBound(parts)
                If Not AddItem(parts(i), maxItems, items, n) Then GoTo TooMany
            Next i
        End If
    End If
    If n < 2 Then
        r = "#DECIDE: give at least two " & what & ", separated by commas or one per cell"
        Exit Function
    End If
    Dim total As Long
    For i = 1 To n
        total = total + Len(items(i))
    Next i
    If total > MAX_LIST_CHARS Then
        r = "#DECIDE: the " & what & " are too long (the limit is " & MAX_LIST_CHARS & " characters in total)"
        Exit Function
    End If
    ReadItems = True
    Exit Function
TooMany:
    r = "#DECIDE: too many " & what & " (the limit is " & maxItems & ")"
End Function

' Adds one trimmed item, skipping blanks. False = no room left.
Private Function AddItem(ByVal t As String, ByVal maxItems As Long, _
                         ByRef items() As String, ByRef n As Long) As Boolean
    AddItem = True
    If IsBlankStr(t) Then Exit Function
    If n >= maxItems Then AddItem = False: Exit Function
    n = n + 1
    items(n) = Trim$(t)
End Function

' Sends one question about ss and reads the answer into v (cached).
' kind is noul, choice or score; maxVal is the highest valid answer.
' For choice, v is the option number (1 to maxVal). False = r holds the error text.
Private Function Ask(ByVal ss As String, ByVal qJson As String, ByVal kind As String, _
                     ByVal maxVal As Long, ByRef v As Double, ByRef r As Variant) As Boolean
    Dim hk As String, body As String, resp As String
    hk = HashKey(ss, qJson)
    If CacheGet(hk, ss, qJson, v) Then Ask = True: Exit Function

    body = "{""model"":""" & MODEL_NAME & """,""state"":""" & JsonEsc(ss) & _
           """,""questions"":{""q"":" & qJson & "}}"
    Dim errNum As Long, eDesc As String
    On Error Resume Next
    resp = AppleScriptTask("DecideHelper.scpt", "decideCall", body)
    errNum = Err.Number: eDesc = Err.Description
    On Error GoTo 0
    If errNum <> 0 Then
        r = "#DECIDE: helper call failed (" & errNum & ": " & eDesc & ") - see README"
        Exit Function
    End If

    If Left$(resp, 8) = "CURLERR:" Then
        r = "#DECIDE: Decider not reachable - is Decider for Mac running? (" & _
            Left$(Trim$(Mid$(resp, 9)), 80) & ")"
        Exit Function
    End If

    Dim p As Long, nb As String, tag As String, minVal As Long
    tag = """" & kind & """:"
    If kind = "choice" Then tag = tag & """o": minVal = 1
    p = InStr(1, resp, tag, vbBinaryCompare)
    If p > 0 Then
        nb = NumberAfter(resp, p + Len(tag))
        If nb Like "*[0-9]*" Then
            v = Val(nb)
            If v >= minVal And v <= maxVal Then
                CachePut hk, ss, qJson, v
                Ask = True
                Exit Function
            End If
        End If
    End If

    p = InStr(1, resp, """message"":""", vbBinaryCompare)
    If p > 0 Then
        Dim e As Long
        p = p + 11
        e = p
        Do While e <= Len(resp)
            If Mid$(resp, e, 1) = "\" Then
                e = e + 2
            ElseIf Mid$(resp, e, 1) = """" Then
                Exit Do
            Else
                e = e + 1
            End If
        Loop
        r = "#DECIDE: " & JsonUnesc(Mid$(resp, p, e - p), 200)
    Else
        r = "#DECIDE: unexpected response: " & Left$(resp, 100)
    End If
End Function

Public Sub DECIDE_CLEAR_CACHE()
    ResetCache
    Application.CalculateFull
End Sub

' Empties the cache without recalculating (safe to call from inside DECIDE).
Private Sub ResetCache()
    Set mHead = Nothing
    mCount = 0
    Erase mState: Erase mQuest: Erase mVal: Erase mNext
End Sub

' Converts an argument to text, locale-independently.
' Returns 0 = ok (out set), 1 = empty (treat as blank), 2 = error/array/multi-cell (#VALUE!).
Private Function ToText(ByVal arg As Variant, ByRef out As String) As Long
    Dim v As Variant
    If TypeName(arg) = "Range" Then
        If arg.Cells.Count <> 1 Then ToText = 2: Exit Function
        v = arg.Value
    Else
        v = arg
    End If
    If IsError(v) Then ToText = 2: Exit Function
    If IsArray(v) Then ToText = 2: Exit Function
    If IsEmpty(v) Then ToText = 1: Exit Function
    Select Case VarType(v)
        Case vbString
            out = v
        Case vbDouble, vbLong, vbInteger, vbCurrency, vbSingle, vbByte
            out = Trim$(Str$(v))
        Case vbBoolean
            If v Then out = "TRUE" Else out = "FALSE"
        Case vbDate
            If CDbl(v) = Int(CDbl(v)) Then
                out = Format$(v, "yyyy-mm-dd")
            Else
                out = Format$(v, "yyyy-mm-dd hh\:nn\:ss")
            End If
        Case Else
            ToText = 2: Exit Function
    End Select
End Function

' True if every character is whitespace/control (<=32), NBSP, U+2028/2029, U+200B or U+FEFF.
Private Function IsBlankStr(ByVal t As String) As Boolean
    Dim i As Long, c As Long
    For i = 1 To Len(t)
        c = AscW(Mid$(t, i, 1)) And &HFFFF&
        If Not (c <= 32 Or c = 160 Or c = &H2028& Or c = &H2029& Or c = &H200B& Or c = &HFEFF&) Then
            Exit Function
        End If
    Next i
    IsBlankStr = True
End Function

Private Function NumberAfter(ByVal t As String, ByVal start As Long) As String
    Dim i As Long, c As String
    i = start
    Do While i <= Len(t) And Mid$(t, i, 1) = " "
        i = i + 1
    Loop
    Dim b As Long: b = i
    Do While i <= Len(t)
        c = Mid$(t, i, 1)
        If InStr("0123456789-.eE+", c) = 0 Then Exit Do
        i = i + 1
    Loop
    NumberAfter = Mid$(t, b, i - b)
End Function

' Unescapes a JSON string body (\" \\ \/ \n \r \t \b \f \uXXXX), capped at maxLen characters.
Private Function JsonUnesc(ByVal t As String, ByVal maxLen As Long) As String
    Dim i As Long, n As Long, c As String, o As String, h As String
    n = Len(t)
    i = 1
    Do While i <= n And Len(o) < maxLen
        c = Mid$(t, i, 1)
        If c = "\" And i < n Then
            i = i + 1
            c = Mid$(t, i, 1)
            Select Case c
                Case "n": o = o & vbLf
                Case "r": o = o & vbCr
                Case "t": o = o & vbTab
                Case "b": o = o & Chr$(8)
                Case "f": o = o & Chr$(12)
                Case "u"
                    h = Mid$(t, i + 1, 4)
                    If Len(h) = 4 And h Like "[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]" Then
                        o = o & ChrW(CLng(Val("&H" & h & "&")))
                        i = i + 4
                    Else
                        o = o & "\u"
                    End If
                Case Else: o = o & c   ' covers \" \\ \/
            End Select
        Else
            o = o & c
        End If
        i = i + 1
    Loop
    JsonUnesc = Left$(o, maxLen)
End Function

Private Function JsonEsc(ByVal t As String) As String
    Dim i As Long, n As Long, c As Long, pos As Long, buf As String
    n = Len(t)
    If n = 0 Then JsonEsc = "": Exit Function
    buf = Space$(6 * n)
    pos = 0
    For i = 1 To n
        c = AscW(Mid$(t, i, 1)) And &HFFFF&
        Select Case c
            Case 92: Mid$(buf, pos + 1, 2) = "\\": pos = pos + 2
            Case 34: Mid$(buf, pos + 1, 2) = "\""": pos = pos + 2
            Case 10: Mid$(buf, pos + 1, 2) = "\n": pos = pos + 2
            Case 13: Mid$(buf, pos + 1, 2) = "\r": pos = pos + 2
            Case 9: Mid$(buf, pos + 1, 2) = "\t": pos = pos + 2
            Case 8: Mid$(buf, pos + 1, 2) = "\b": pos = pos + 2
            Case 12: Mid$(buf, pos + 1, 2) = "\f": pos = pos + 2
            Case Is < 32, Is > 126
                Mid$(buf, pos + 1, 6) = "\u" & Right$("0000" & Hex$(c), 4)
                pos = pos + 6
            Case Else
                Mid$(buf, pos + 1, 1) = Chr$(c): pos = pos + 1
        End Select
    Next i
    JsonEsc = Left$(buf, pos)
End Function

Private Function HashKey(ByVal a As String, ByVal b As String) As String
    Dim t As String, i As Long, c As Long, h1 As Long, h2 As Long
    t = a & ChrW(1) & b
    h1 = 5381: h2 = 7
    For i = 1 To Len(t)
        c = AscW(Mid$(t, i, 1)) And &HFFFF&
        h1 = (h1 * 33 + c) Mod 16777213
        h2 = (h2 * 31 + c) Mod 16777199
    Next i
    HashKey = "k" & Hex$(h1) & "_" & Hex$(h2) & "_" & Len(t)
End Function

Private Function CacheGet(ByVal hk As String, ByVal a As String, ByVal b As String, ByRef v As Double) As Boolean
    If mHead Is Nothing Then Exit Function
    Dim idx As Long
    On Error Resume Next
    idx = 0
    idx = mHead(hk)
    On Error GoTo 0
    Do While idx > 0
        If StrComp(mState(idx), a, vbBinaryCompare) = 0 And _
           StrComp(mQuest(idx), b, vbBinaryCompare) = 0 Then
            v = mVal(idx): CacheGet = True: Exit Function
        End If
        idx = mNext(idx)
    Loop
End Function

Private Sub CachePut(ByVal hk As String, ByVal a As String, ByVal b As String, ByVal v As Double)
    If mCount >= CACHE_MAX Then ResetCache   ' cap: clear and start over
    If mHead Is Nothing Then Set mHead = New Collection
    If mCount = 0 Then
        ReDim mState(1 To 256): ReDim mQuest(1 To 256)
        ReDim mVal(1 To 256): ReDim mNext(1 To 256)
    ElseIf mCount >= UBound(mState) Then
        ReDim Preserve mState(1 To mCount * 2): ReDim Preserve mQuest(1 To mCount * 2)
        ReDim Preserve mVal(1 To mCount * 2): ReDim Preserve mNext(1 To mCount * 2)
    End If
    mCount = mCount + 1
    mState(mCount) = a: mQuest(mCount) = b: mVal(mCount) = v
    Dim old As Long
    On Error Resume Next
    old = 0
    old = mHead(hk)
    mHead.Remove hk
    On Error GoTo 0
    mNext(mCount) = old
    mHead.Add mCount, hk
End Sub

#Else

Public Function DECIDE(state As Variant, question As Variant) As Variant
    DECIDE = "#DECIDE: Mac only"
End Function

Public Function DECIDE_CHOICE(state As Variant, question As Variant, options As Variant) As Variant
    DECIDE_CHOICE = "#DECIDE: Mac only"
End Function

Public Function DECIDE_SCORE(state As Variant, question As Variant, levels As Variant) As Variant
    DECIDE_SCORE = "#DECIDE: Mac only"
End Function

Public Sub DECIDE_CLEAR_CACHE()
End Sub

#End If
