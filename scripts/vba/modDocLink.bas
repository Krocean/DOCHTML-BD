' DOCHTML-BD: what a page and the document say to each other (the "word" object of a page).

Option Explicit

' ---------------------------------------------------------------------------
'  A page names a thing of the document by a key:
'     customer            a content control with that tag or title, else a bookmark, else a document variable
'     cc:customer         a content control        bm:total      a bookmark
'     var:rate            a document variable      prop:Title    a document property
'  and a table by:  the title of the table (Table properties > Alt text), a bookmark in it, or "#2" (the second).
'
'  Both systems: the values a page reads are written as a script (a page in a browser has no Word to ask).
'  Windows: the page asks and the document answers, both ways, while the page runs in the document.
'     page -> document   "wd.<command>" + line feed + id + (Chr 31 + argument)...
'     document -> page   "r" + Chr 31 + id + Chr 31 + "1" or "0" + Chr 31 + answer
'                        "w" + Chr 31 + id of the watch + Chr 31 + new value
'  In an answer a table is rows separated by Chr 30, cells by Chr 31.
' ---------------------------------------------------------------------------

Private Const MAX_TEXT As Long = 200000         ' the longest text of one value that is passed on
Private mTheme As String

#If Mac Then
#Else
Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long

' What the pages watch. kind: "v" a value, "t" a table, "h" the headings, "s" the numbers of the document,
' "sel" the selection (told by Word, not looked at in turns).
Private Const W_MAX As Long = 96
Private mWN As Long
Private mWPage(1 To W_MAX) As Long, mWId(1 To W_MAX) As String, mWKind(1 To W_MAX) As String, mWKey(1 To W_MAX) As String
Private mWLast(1 To W_MAX) As String, mWHas(1 To W_MAX) As Boolean, mWAt(1 To W_MAX) As Double, mWCost(1 To W_MAX) As Double
Private mWObj(1 To W_MAX) As Object, mWDue(1 To W_MAX) As Boolean, mWLen(1 To W_MAX) As Long
' what the last look after a change of the text cost (a look at unchanged text is quick and says nothing)
Private mWSlow(1 To W_MAX) As Double
Private mWNext As Long, mFeedAt As Double, mSelN As Long, mLen As Long, mLenAt As Double, mFeedLen As Long
#End If

' =========================================================================== both systems: reading

Private Function U31() As String
    U31 = ChrW$(31)
End Function

Private Function U30() As String
    U30 = ChrW$(30)
End Function

' Text of the document as a page gets it: ends of paragraphs and line breaks are line feeds; the marks of Word
' (ends of cells, field codes, anchors of pictures and notes) are gone.
Public Function DlClean(ByVal s As String) As String
    Dim i As Long, c As Long, n As Long, buf As String, pos As Long, depth As Long, codes As Long
    Dim st(0 To 24) As Long
    On Error GoTo Fail
    If Len(s) > MAX_TEXT Then s = Left$(s, MAX_TEXT)
    n = Len(s)
    If n = 0 Then Exit Function
    If Not (s Like "*[" & ChrW$(1) & "-" & ChrW$(8) & ChrW$(11) & "-" & ChrW$(31) & "]*") Then
        DlClean = s
        Exit Function
    End If
    buf = Space$(n)
    For i = 1 To n
        c = AscW(Mid$(s, i, 1))
        If c >= 32 Or c = 9 Or c = 10 Or c < 0 Then
            If codes = 0 Then
                pos = pos + 1
                Mid$(buf, pos, 1) = Mid$(s, i, 1)
            End If
        ElseIf c = 19 Then
            ' a field begins: its code is not text
            If depth < 24 Then
                depth = depth + 1
                st(depth) = 0
                codes = codes + 1
            End If
        ElseIf c = 20 Then
            ' ... its result is
            If depth > 0 Then
                If st(depth) = 0 Then
                    st(depth) = 1
                    codes = codes - 1
                End If
            End If
        ElseIf c = 21 Then
            If depth > 0 Then
                If st(depth) = 0 Then codes = codes - 1
                depth = depth - 1
            End If
        ElseIf codes = 0 Then
            If c = 13 Or c = 11 Or c = 12 Or c = 14 Then
                pos = pos + 1
                Mid$(buf, pos, 1) = vbLf
            ElseIf c = 30 Then
                ' a hyphen that does not break
                pos = pos + 1
                Mid$(buf, pos, 1) = "-"
            End If
        End If
    Next i
    DlClean = Left$(buf, pos)
    Exit Function
Fail:
    DlClean = ""
End Function

Private Function TrimNl(ByVal s As String) As String
    Do While Len(s) > 0
        If Right$(s, 1) <> vbLf Then Exit Do
        s = Left$(s, Len(s) - 1)
    Loop
    TrimNl = s
End Function

' A text as a JavaScript string in plain ASCII.
Public Function DlJs(ByVal s As String) As String
    Dim i As Long, c As Long, n As Long, buf As String, pos As Long
    n = Len(s)
    If n = 0 Then
        DlJs = """"""
        Exit Function
    End If
    buf = Space$(n * 6 + 2)
    Mid$(buf, 1, 1) = """"
    pos = 2
    For i = 1 To n
        c = AscW(Mid$(s, i, 1))
        If c < 0 Then c = c + 65536
        If c >= 32 And c < 127 And c <> 34 And c <> 92 And c <> 60 Then
            Mid$(buf, pos, 1) = Mid$(s, i, 1)
            pos = pos + 1
        Else
            Mid$(buf, pos, 6) = "\u" & Right$("000" & Hex$(c), 4)
            pos = pos + 6
        End If
    Next i
    Mid$(buf, pos, 1) = """"
    DlJs = Left$(buf, pos)
End Function

Private Function FindCc(ByVal nm As String) As Object
    Dim ccs As Object
    On Error Resume Next
    If Len(nm) = 0 Then Exit Function
    Set ccs = ThisDocument.SelectContentControlsByTag(nm)
    If Not ccs Is Nothing Then
        If ccs.Count > 0 Then
            Set FindCc = ccs.Item(1)
            Exit Function
        End If
    End If
    Set ccs = Nothing
    Set ccs = ThisDocument.SelectContentControlsByTitle(nm)
    If Not ccs Is Nothing Then
        If ccs.Count > 0 Then Set FindCc = ccs.Item(1)
    End If
End Function

' The value of a content control: its text; "true" or "false" for a check box; "" while it shows its prompt.
Private Function CcText(ByVal c As Object, ByRef ok As Boolean) As String
    On Error GoTo Fail
    ' 8 = check box
    If c.Type = 8 Then
        If c.Checked Then
            CcText = "true"
        Else
            CcText = "false"
        End If
    ElseIf c.ShowingPlaceholderText Then
        CcText = ""
    Else
        CcText = TrimNl(DlClean(c.Range.Text))
    End If
    ok = True
    Exit Function
Fail:
    ok = False
End Function

Private Function BmExists(ByVal nm As String) As Boolean
    On Error GoTo Fail
    If Len(nm) = 0 Or Len(nm) > 40 Then Exit Function
    BmExists = ThisDocument.Bookmarks.Exists(nm)
    Exit Function
Fail:
End Function

Private Function VarGet(ByVal nm As String, ByRef v As String) As Boolean
    On Error GoTo Fail
    v = ThisDocument.Variables(nm).Value
    VarGet = True
    Exit Function
Fail:
    v = ""
End Function

Private Function PropGet(ByVal nm As String, ByRef v As String) As Boolean
    Dim p As Object
    On Error Resume Next
    Set p = ThisDocument.BuiltInDocumentProperties(nm)
    If p Is Nothing Then Set p = ThisDocument.CustomDocumentProperties(nm)
    If p Is Nothing Then Exit Function
    Err.Clear
    v = CStr(p.Value)
    PropGet = (Err.Number = 0)
End Function

' What a key names: 1 a content control (obj), 2 a bookmark, 3 a document variable, 4 a document property;
' 0 = nothing in the document has that name. nm = the name without its prefix.
Private Function Resolve(ByVal key As String, ByRef nm As String, ByRef obj As Object) As Long
    Dim k As Long, pre As String, v As String
    On Error GoTo Fail
    Set obj = Nothing
    k = InStr(1, key, ":", vbBinaryCompare)
    If k >= 3 And k <= 5 Then
        pre = LCase$(Left$(key, k - 1))
        nm = Mid$(key, k + 1)
        If pre = "cc" Then
            Set obj = FindCc(nm)
            If Not obj Is Nothing Then Resolve = 1
            Exit Function
        ElseIf pre = "bm" Then
            If BmExists(nm) Then Resolve = 2
            Exit Function
        ElseIf pre = "var" Then
            Resolve = 3
            Exit Function
        ElseIf pre = "prop" Then
            Resolve = 4
            Exit Function
        End If
    End If
    nm = key
    Set obj = FindCc(nm)
    If Not obj Is Nothing Then
        Resolve = 1
    ElseIf BmExists(nm) Then
        Resolve = 2
    ElseIf VarGet(nm, v) Then
        Resolve = 3
    End If
    Exit Function
Fail:
End Function

' The value a key names. found = False when nothing in the document has that name.
Public Function DlGet(ByVal key As String, ByRef found As Boolean) As String
    Dim nm As String, obj As Object, v As String
    On Error GoTo Fail
    found = False
    Select Case Resolve(key, nm, obj)
    Case 1
        DlGet = CcText(obj, found)
    Case 2
        DlGet = TrimNl(DlClean(ThisDocument.Bookmarks(nm).Range.Text))
        found = True
    Case 3
        found = VarGet(nm, v)
        DlGet = v
    Case 4
        found = PropGet(nm, v)
        DlGet = v
    End Select
    Exit Function
Fail:
    found = False
End Function

' The table a key names (Nothing when there is none).
Public Function DlFindTable(ByVal key As String) As Object
    Dim t As Object, k As Long, nm As String, ttl As String
    On Error Resume Next
    If Left$(key, 1) = "#" Then
        k = CLng(Val(Mid$(key, 2)))
        If k >= 1 And k <= ThisDocument.Tables.Count Then Set DlFindTable = ThisDocument.Tables(k)
        Exit Function
    End If
    nm = key
    If LCase$(Left$(nm, 3)) = "bm:" Then
        nm = Mid$(nm, 4)
    Else
        For Each t In ThisDocument.Tables
            ttl = ""
            ttl = t.Title
            If Len(ttl) > 0 Then
                If StrComp(ttl, key, vbTextCompare) = 0 Then
                    Set DlFindTable = t
                    Exit Function
                End If
            End If
        Next t
    End If
    If BmExists(nm) Then
        If ThisDocument.Bookmarks(nm).Range.Tables.Count > 0 Then Set DlFindTable = ThisDocument.Bookmarks(nm).Range.Tables(1)
    End If
End Function

' The cells of a table: rows separated by Chr 30, cells by Chr 31. ok = False when the table cannot be read.
Public Function DlTable(ByVal tbl As Object, ByRef ok As Boolean) As String
    Dim raw As String, parts() As String, cols As Long, rows As Long, n As Long, r As Long, c As Long
    Dim cells() As String, out() As String, cl As Object, sepCell As String, t As String, uniform As Boolean
    ok = False
    sepCell = vbCr & ChrW$(7)
    On Error Resume Next
    uniform = tbl.Uniform
    If Err.Number <> 0 Then uniform = False
    Err.Clear
    On Error GoTo Slow
    If uniform Then
        ' one call for the whole table: the text of the cells in reading order, each cell and each row closed
        ' by the same mark
        raw = tbl.Range.Text
        cols = tbl.Columns.Count
        parts = Split(raw, sepCell)
        n = UBound(parts)
        If cols >= 1 And n >= cols + 1 Then
            If n Mod (cols + 1) = 0 Then
                rows = n \ (cols + 1)
                ReDim out(0 To rows - 1)
                ReDim cells(0 To cols - 1)
                For r = 0 To rows - 1
                    For c = 0 To cols - 1
                        cells(c) = DlClean(parts(r * (cols + 1) + c))
                    Next c
                    out(r) = Join(cells, U31())
                Next r
                DlTable = Join(out, U30())
                ok = True
                Exit Function
            End If
        End If
    End If
Slow:
    ' a table with merged cells or tables in its cells: cell by cell
    On Error GoTo Fail
    rows = tbl.Rows.Count
    If rows < 1 Then GoTo Fail
    ReDim out(0 To rows - 1)
    For Each cl In tbl.Range.Cells
        r = cl.RowIndex - 1
        If r >= 0 And r < rows Then
            t = cl.Range.Text
            If Right$(t, 2) = sepCell Then t = Left$(t, Len(t) - 2)
            t = DlClean(t)
            If cl.ColumnIndex > 1 Or Len(out(r)) > 0 Then
                out(r) = out(r) & U31() & t
            Else
                out(r) = t
            End If
        End If
    Next cl
    DlTable = Join(out, U30())
    ok = True
    Exit Function
Fail:
    ok = False
End Function

' The headings of the document in their order: "level Chr31 text" separated by Chr 30.
Public Function DlHeadings() As String
    Dim items As Variant, i As Long, s As String, t As String, lvl As Long, out() As String, n As Long
    On Error GoTo Fail
    ' 1 = headings
    items = ThisDocument.GetCrossReferenceItems(1)
    If IsEmpty(items) Then Exit Function
    If Not IsArray(items) Then Exit Function
    n = UBound(items) - LBound(items) + 1
    If n < 1 Then Exit Function
    ReDim out(0 To n - 1)
    For i = 0 To n - 1
        s = CStr(items(LBound(items) + i))
        t = LTrim$(s)
        ' Word indents a heading by two spaces for every level below the first
        lvl = (Len(s) - Len(t)) \ 2 + 1
        If lvl > 9 Then lvl = 9
        out(i) = lvl & U31() & DlClean(RTrim$(t))
    Next i
    DlHeadings = Join(out, U30())
    Exit Function
Fail:
End Function

' Words, characters, characters with spaces, paragraphs and pages of the document, separated by Chr 31.
Public Function DlStats() As String
    Dim w As Long, ch As Long, chs As Long, p As Long, pg As Long
    On Error Resume Next
    w = ThisDocument.ComputeStatistics(0)
    ch = ThisDocument.ComputeStatistics(3)
    chs = ThisDocument.ComputeStatistics(5)
    p = ThisDocument.ComputeStatistics(4)
    pg = ThisDocument.ComputeStatistics(2)
    DlStats = w & U31() & ch & U31() & chs & U31() & p & U31() & pg
End Function

Private Function Hex6(ByVal v As Long, ByVal fallback As String) As String
    ' a colour with something in its highest byte is "automatic" or a colour of the theme
    If (v And &HFF000000) <> 0 Then
        Hex6 = fallback
        Exit Function
    End If
    Hex6 = "#" & Right$("0" & Hex$(v And &HFF&), 2) & Right$("0" & Hex$((v \ &H100&) And &HFF&), 2) & Right$("0" & Hex$((v \ &H10000) And &HFF&), 2)
End Function

' The name of a font of a style; a font of the theme ("+Body") is looked up in the theme.
Private Function FontName(ByVal nm As String, ByVal major As Boolean, ByVal script As Long) As String
    Dim fs As Object
    On Error Resume Next
    FontName = nm
    If Left$(nm, 1) <> "+" And Len(nm) > 0 Then Exit Function
    FontName = ""
    Set fs = ThisDocument.DocumentTheme.ThemeFontScheme
    If major Then
        FontName = fs.MajorFont.Item(script).Name
    Else
        FontName = fs.MinorFont.Item(script).Name
    End If
End Function

' The look of the document, for a page that wants to fit in: fonts, sizes and colours, as a JavaScript object.
Public Function DlTheme(Optional ByVal again As Boolean = False) As String
    Dim st As Object, f As String, fea As String, sz As Double, col As String, hf As String, hfea As String, hcol As String
    Dim acc As String, i As Long, cs As Object, link As String, v As Long, d2 As String, l2 As String
    On Error Resume Next
    If Len(mTheme) > 0 And Not again Then
        DlTheme = mTheme
        Exit Function
    End If
    sz = 11
    col = "#000000"
    hcol = "#000000"
    ' -1 = the style of body text
    Set st = ThisDocument.Styles(-1)
    If Not st Is Nothing Then
        f = FontName(st.Font.Name, False, 1)
        fea = FontName(st.Font.NameFarEast, False, 2)
        sz = st.Font.Size
        col = Hex6(st.Font.Color, "#000000")
    End If
    ' -2 = the style of a first-level heading
    Set st = Nothing
    Set st = ThisDocument.Styles(-2)
    If Not st Is Nothing Then
        hf = FontName(st.Font.Name, True, 1)
        hfea = FontName(st.Font.NameFarEast, True, 2)
        hcol = Hex6(st.Font.Color, "")
    End If
    Set cs = ThisDocument.DocumentTheme.ThemeColorScheme
    If Not cs Is Nothing Then
        ' 5 to 10 = the six accent colours, 11 = links, 3 and 4 = the second dark and light colour
        For i = 5 To 10
            v = -1
            v = cs.Colors(i).RGB
            If i > 5 Then acc = acc & ","
            acc = acc & """" & Hex6(v, "#808080") & """"
        Next i
        v = -1
        v = cs.Colors(11).RGB
        link = Hex6(v, "#0563c1")
        v = -1
        v = cs.Colors(3).RGB
        d2 = Hex6(v, "#44546a")
        v = -1
        v = cs.Colors(4).RGB
        l2 = Hex6(v, "#e7e6e6")
    End If
    If Len(acc) = 0 Then acc = """#4472c4"",""#ed7d31"",""#a5a5a5"",""#ffc000"",""#5b9bd5"",""#70ad47"""
    If Len(link) = 0 Then link = "#0563c1"
    If Len(d2) = 0 Then d2 = "#44546a"
    If Len(l2) = 0 Then l2 = "#e7e6e6"
    If Len(hcol) = 0 Then hcol = LCase$(Mid$(acc, 2, 7))
    If sz < 1 Or sz > 400 Then sz = 11
    mTheme = "{""font"":" & DlJs(f) & ",""fontEA"":" & DlJs(fea) & ",""size"":" & Trim$(Str$(sz)) & ",""color"":""" & LCase$(col) & """,""headingFont"":" & DlJs(hf) & ",""headingFontEA"":" & DlJs(hfea) & ",""headingColor"":""" & LCase$(hcol) & """,""accents"":[" & LCase$(acc) & "],""link"":""" & LCase$(link) & """,""dark2"":""" & LCase$(d2) & """,""light2"":""" & LCase$(l2) & """}"
    DlTheme = mTheme
End Function

' The rows of a table (Chr 30, Chr 31) as a JavaScript array of arrays.
Private Function TableJs(ByVal s As String) As String
    Dim rows() As String, cells() As String, r As Long, c As Long, out() As String, one() As String
    On Error GoTo Fail
    If Len(s) = 0 Then
        TableJs = "[]"
        Exit Function
    End If
    rows = Split(s, U30())
    ReDim out(0 To UBound(rows))
    For r = 0 To UBound(rows)
        cells = Split(rows(r), U31())
        If UBound(cells) < 0 Then
            out(r) = "[]"
        Else
            ReDim one(0 To UBound(cells))
            For c = 0 To UBound(cells)
                one(c) = DlJs(cells(c))
            Next c
            out(r) = "[" & Join(one, ",") & "]"
        End If
    Next r
    TableJs = "[" & Join(out, ",") & "]"
    Exit Function
Fail:
    TableJs = "[]"
End Function

Private Function HeadingsJs(ByVal s As String) As String
    Dim rows() As String, r As Long, out() As String, k As Long
    On Error GoTo Fail
    If Len(s) = 0 Then
        HeadingsJs = "[]"
        Exit Function
    End If
    rows = Split(s, U30())
    ReDim out(0 To UBound(rows))
    For r = 0 To UBound(rows)
        k = InStr(1, rows(r), U31(), vbBinaryCompare)
        out(r) = "[" & CLng(Val(Left$(rows(r), k - 1))) & "," & DlJs(Mid$(rows(r), k + 1)) & "]"
    Next r
    HeadingsJs = "[" & Join(out, ",") & "]"
    Exit Function
Fail:
    HeadingsJs = "[]"
End Function

Private Function StatsJs(ByVal s As String) As String
    Dim p() As String
    On Error GoTo Fail
    p = Split(s, U31())
    StatsJs = "{""words"":" & CLng(Val(p(0))) & ",""chars"":" & CLng(Val(p(1))) & ",""charsWithSpaces"":" & CLng(Val(p(2))) & ",""paragraphs"":" & CLng(Val(p(3))) & ",""pages"":" & CLng(Val(p(4))) & "}"
    Exit Function
Fail:
    StatsJs = "null"
End Function

' What page n gets of the document when it starts, as a JavaScript object: the look of the document, what the
' page kept in the document, and the values it is known to read. everything: also every named content control
' and bookmark (for a page in a browser, which cannot ask for more).
Private Function SnapBody(ByVal n As Long, ByVal live As Boolean, ByVal everything As Boolean) As String
    Dim part As Object, uses As Object, u As Object, t As String, key As String, v As String, found As Boolean, ok As Boolean
    Dim vals As String, tabs As String, heads As String, stats As String, state As String, seen As String
    Dim tbl As Object, c As Object, b As Object, cnt As Long, nm As String
    On Error Resume Next
    heads = "null"
    stats = "null"
    seen = vbLf
    Set part = DhPart()
    If Not part Is Nothing Then
        Set uses = part.SelectNodes("/*/use[@p='" & n & "']")
        If Not uses Is Nothing Then
            For Each u In uses
                t = u.Text
                If t = "h" Then
                    heads = HeadingsJs(DlHeadings())
                ElseIf t = "s" Then
                    stats = StatsJs(DlStats())
                ElseIf Left$(t, 2) = "v|" Then
                    key = Mid$(t, 3)
                    If InStr(1, seen, vbLf & "v" & key & vbLf, vbBinaryCompare) = 0 Then
                        seen = seen & "v" & key & vbLf
                        v = DlGet(key, found)
                        If found Then
                            If Len(vals) > 0 Then vals = vals & ","
                            vals = vals & DlJs(key) & ":" & DlJs(v)
                        End If
                    End If
                ElseIf Left$(t, 2) = "t|" Then
                    key = Mid$(t, 3)
                    If InStr(1, seen, vbLf & "t" & key & vbLf, vbBinaryCompare) = 0 Then
                        seen = seen & "t" & key & vbLf
                        Set tbl = Nothing
                        Set tbl = DlFindTable(key)
                        If Not tbl Is Nothing Then
                            v = DlTable(tbl, ok)
                            If ok Then
                                If Len(tabs) > 0 Then tabs = tabs & ","
                                tabs = tabs & DlJs(key) & ":" & TableJs(v)
                            End If
                        End If
                    End If
                End If
            Next u
        End If
    End If
    If everything Then
        cnt = 0
        For Each c In ThisDocument.ContentControls
            nm = ""
            nm = c.Tag
            If Len(nm) = 0 Then nm = c.Title
            If Len(nm) > 0 Then
                If InStr(1, seen, vbLf & "v" & nm & vbLf, vbBinaryCompare) = 0 Then
                    seen = seen & "v" & nm & vbLf
                    v = CcText(c, ok)
                    If ok Then
                        If Len(vals) > 0 Then vals = vals & ","
                        vals = vals & DlJs(nm) & ":" & DlJs(v)
                    End If
                End If
            End If
            cnt = cnt + 1
            If cnt >= 200 Then Exit For
        Next c
        cnt = 0
        For Each b In ThisDocument.Bookmarks
            nm = ""
            nm = b.Name
            If Len(nm) > 0 And Left$(nm, 1) <> "_" And Left$(nm, 3) <> "dh_" Then
                If InStr(1, seen, vbLf & "v" & nm & vbLf, vbBinaryCompare) = 0 Then
                    seen = seen & "v" & nm & vbLf
                    v = TrimNl(DlClean(Left$(b.Range.Text, 4000)))
                    If Len(vals) > 0 Then vals = vals & ","
                    vals = vals & DlJs(nm) & ":" & DlJs(v)
                End If
            End If
            cnt = cnt + 1
            If cnt >= 200 Then Exit For
        Next b
        If heads = "null" Then heads = HeadingsJs(DlHeadings())
        If stats = "null" Then stats = StatsJs(DlStats())
    End If
    If VarGet("dochtml_state_" & n, v) Then
        state = DlJs(v)
    Else
        state = "null"
    End If
    nm = ""
    nm = ThisDocument.Name
    SnapBody = "{""n"":" & n & ",""live"":" & IIf(live, "true", "false") & ",""ver"":""" & DH_VERSION & """,""mode"":""" & DhMode(n) & """,""doc"":{""name"":" & DlJs(nm) & "},""theme"":" & DlTheme() & ",""state"":" & state & ",""vals"":{" & vals & "},""tables"":{" & tabs & "},""headings"":" & heads & ",""stats"":" & stats & "}"
End Function

' The script a page in the document runs first.
Public Function DlStartJs(ByVal n As Long) As String
    DlStartJs = "window.__dochtml=" & SnapBody(n, True, False) & ";"
End Function

' The script with the values of the document for a page that is opened in a browser (word-snapshot.js).
Public Function DlSnapshotJs(ByVal n As Long) As String
    DlSnapshotJs = "window.__dochtml_snapshot=" & SnapBody(n, False, True) & ";if(window.__dochtml_onsnap){window.__dochtml_onsnap()}"
End Function

#If Mac Then

Public Sub DlPoke()
End Sub

#Else

' =========================================================================== Windows: the page asks

Private Function Arg(ByRef p() As String, ByVal i As Long) As String
    If i >= LBound(p) And i <= UBound(p) Then Arg = p(i)
End Function

' Everything from argument i on (an argument that may itself hold Chr 31).
Private Function Rest(ByRef p() As String, ByVal i As Long) As String
    Dim k As Long, s As String
    For k = i To UBound(p)
        If k > i Then s = s & U31()
        s = s & p(k)
    Next k
    Rest = s
End Function

Private Sub Reply(ByVal page As Long, ByVal id As String, ByVal ok As Boolean, ByVal payload As String)
    DhPost page, "r" & U31() & id & U31() & IIf(ok, "1", "0") & U31() & payload
End Sub

' Text of a page as the document takes it: a line feed is the end of a paragraph.
Private Function VbText(ByVal s As String) As String
    s = Replace(s, vbCrLf, vbLf)
    VbText = Replace(s, vbLf, vbCr)
End Function

Private Function Truthy(ByVal s As String) As Boolean
    s = LCase$(Trim$(s))
    Truthy = (s = "true" Or s = "1" Or s = "yes" Or s = "on")
End Function

Private Function UndoBegin() As Object
    Dim r As Object
    On Error Resume Next
    Set r = Application.UndoRecord
    r.StartCustomRecord "HTML"
    Set UndoBegin = r
End Function

Private Sub UndoEnd(ByVal r As Object)
    On Error Resume Next
    If Not r Is Nothing Then r.EndCustomRecord
End Sub

' The fields that show a document variable (type 64) or a property (85) with this name follow its new value.
Private Sub UpdateFields(ByVal fieldType As Long, ByVal nm As String)
    Dim f As Object, cnt As Long
    On Error Resume Next
    For Each f In ThisDocument.Fields
        If f.Type = fieldType Then
            If InStr(1, f.Code.Text, nm, vbTextCompare) > 0 Then f.Update
        End If
        cnt = cnt + 1
        If cnt > 5000 Then Exit For
    Next f
End Sub

' Writes a value into the document. False with why when that was not possible.
Public Function DlSet(ByVal key As String, ByVal value As String, ByRef why As String) As Boolean
    Dim nm As String, obj As Object, kind As Long, cur As String, ok As Boolean, rng As Object, rec As Object
    Dim t As Long, e As Object, picked As Boolean, p As Object
    On Error GoTo Fail
    If Len(value) > MAX_TEXT Then value = Left$(value, MAX_TEXT)
    kind = Resolve(key, nm, obj)
    Select Case kind
    Case 0
        why = "nothing in the document is named " & Left$(key, 80)
        Exit Function
    Case 1
        cur = CcText(obj, ok)
        If ok And cur = value Then
            DlSet = True
            Exit Function
        End If
        If obj.LockContents Then
            why = "the content control is locked"
            Exit Function
        End If
        t = obj.Type
        Set rec = UndoBegin()
        If t = 8 Then
            obj.Checked = Truthy(value)
        ElseIf t = 3 Or t = 4 Then
            ' a list of choices: the one with this text (or this value) is chosen
            For Each e In obj.DropdownListEntries
                If e.Text = value Or e.value = value Then
                    e.Select
                    picked = True
                    Exit For
                End If
            Next e
            If Not picked Then
                If t = 3 Then
                    obj.Range.Text = value
                Else
                    UndoEnd rec
                    why = "the list has no such choice"
                    Exit Function
                End If
            End If
        ElseIf t = 2 Or t = 7 Or t = 9 Then
            UndoEnd rec
            why = "this kind of content control holds no text"
            Exit Function
        ElseIf t = 1 Then
            ' plain text: one paragraph (line breaks when the control allows several lines)
            If obj.MultiLine Then
                obj.Range.Text = Replace(Replace(value, vbCrLf, vbLf), vbLf, ChrW$(11))
            Else
                obj.Range.Text = Replace(Replace(value, vbCrLf, " "), vbLf, " ")
            End If
        Else
            obj.Range.Text = VbText(value)
        End If
        UndoEnd rec
    Case 2
        Set rng = ThisDocument.Bookmarks(nm).Range
        cur = TrimNl(DlClean(rng.Text))
        If cur = value Then
            DlSet = True
            Exit Function
        End If
        Set rec = UndoBegin()
        rng.Text = VbText(value)
        ' the text of a bookmark that is replaced takes the bookmark with it: it is set again around the new text
        ThisDocument.Bookmarks.Add nm, rng
        UndoEnd rec
    Case 3
        If Left$(LCase$(nm), 8) = "dochtml_" Then
            why = "this name belongs to doc-html"
            Exit Function
        End If
        ok = VarGet(nm, cur)
        If ok And cur = value Then
            DlSet = True
            Exit Function
        End If
        If Len(value) > 65000 Then
            why = "a document variable holds 65000 characters at most"
            Exit Function
        End If
        Set rec = UndoBegin()
        If Len(value) = 0 Then
            If ok Then ThisDocument.Variables(nm).Delete
        ElseIf ok Then
            ThisDocument.Variables(nm).value = value
        Else
            ThisDocument.Variables.Add nm, value
        End If
        UpdateFields 64, nm
        UndoEnd rec
    Case 4
        ok = PropGet(nm, cur)
        If ok And cur = value Then
            DlSet = True
            Exit Function
        End If
        Set rec = UndoBegin()
        On Error Resume Next
        Set p = ThisDocument.BuiltInDocumentProperties(nm)
        If Not p Is Nothing Then
            Err.Clear
            p.value = value
            If Err.Number <> 0 Then
                why = "this property cannot be written"
                UndoEnd rec
                Exit Function
            End If
        Else
            Set p = ThisDocument.CustomDocumentProperties(nm)
            Err.Clear
            If p Is Nothing Then
                ' 4 = a property that holds text
                ThisDocument.CustomDocumentProperties.Add nm, False, 4, value
            Else
                p.value = value
            End If
            If Err.Number <> 0 Then
                why = "this property cannot be written"
                UndoEnd rec
                Exit Function
            End If
        End If
        On Error GoTo Fail
        UpdateFields 85, nm
        UndoEnd rec
    End Select
    DlSet = True
    DlPoke
    Exit Function
Fail:
    why = "Word: " & Err.Description
    On Error Resume Next
    UndoEnd rec
End Function

Private Function SetCell(ByVal key As String, ByVal r As Long, ByVal c As Long, ByVal value As String, ByRef why As String) As Boolean
    Dim tbl As Object, cl As Object, t As String, rec As Object
    On Error GoTo Fail
    Set tbl = DlFindTable(key)
    If tbl Is Nothing Then
        why = "the document has no table named " & Left$(key, 80)
        Exit Function
    End If
    Set cl = tbl.Cell(r + 1, c + 1)
    t = cl.Range.Text
    If Right$(t, 2) = vbCr & ChrW$(7) Then t = Left$(t, Len(t) - 2)
    If DlClean(t) = value Then
        SetCell = True
        Exit Function
    End If
    Set rec = UndoBegin()
    cl.Range.Text = VbText(value)
    UndoEnd rec
    SetCell = True
    DlPoke
    Exit Function
Fail:
    why = "Word: " & Err.Description
    On Error Resume Next
    UndoEnd rec
End Function

Private Function AddRow(ByVal key As String, ByRef p() As String, ByVal first As Long, ByRef why As String) As Boolean
    Dim tbl As Object, row As Object, c As Long, rec As Object
    On Error GoTo Fail
    Set tbl = DlFindTable(key)
    If tbl Is Nothing Then
        why = "the document has no table named " & Left$(key, 80)
        Exit Function
    End If
    Set rec = UndoBegin()
    Set row = tbl.Rows.Add
    For c = first To UBound(p)
        If c - first + 1 > row.Cells.Count Then Exit For
        If Len(p(c)) > 0 Then row.Cells(c - first + 1).Range.Text = VbText(p(c))
    Next c
    UndoEnd rec
    AddRow = True
    DlPoke
    Exit Function
Fail:
    why = "Word: " & Err.Description
    On Error Resume Next
    UndoEnd rec
End Function

' The selection of the person in the text of this document. ok = False when it is somewhere else.
Private Function SelText(ByRef st As Long, ByRef en As Long, ByRef ok As Boolean) As String
    Dim sel As Object, r As Object
    On Error GoTo Fail
    ok = False
    If Not Application.ActiveDocument Is ThisDocument Then Exit Function
    Set sel = Application.Selection
    ' 1 = the main text
    If sel.StoryType <> 1 Then Exit Function
    st = sel.Start
    en = sel.End
    If en > st Then
        If en - st > 20000 Then
            Set r = ThisDocument.Range(st, st + 20000)
        Else
            Set r = sel.Range
        End If
        SelText = TrimNl(DlClean(r.Text))
    End If
    ok = True
    Exit Function
Fail:
    ok = False
End Function

' Word says the selection changed: the pages that watch it hear of it.
Public Sub DlSelection()
    Dim i As Long, t As String, st As Long, en As Long, ok As Boolean, got As Boolean, msg As String
    On Error Resume Next
    If mSelN = 0 Then Exit Sub
    For i = 1 To mWN
        If mWPage(i) > 0 And mWKind(i) = "sel" Then
            If Not got Then
                t = SelText(st, en, ok)
                got = True
                If Not ok Then Exit Sub
                msg = st & U31() & en & U31() & t
            End If
            If msg <> mWLast(i) Or Not mWHas(i) Then
                mWLast(i) = msg
                mWHas(i) = True
                DhPost mWPage(i), "w" & U31() & mWId(i) & U31() & msg
            End If
        End If
    Next i
End Sub

' Puts the place a page names in front of the person: a content control, a bookmark, a table, "heading:3",
' "page:2", "start", "end".
Private Function DoGoto(ByVal page As Long, ByVal target As String) As Boolean
    Dim rng As Object, nm As String, obj As Object, lt As String, tbl As Object, k As Long
    On Error GoTo Fail
    lt = LCase$(target)
    If Left$(lt, 8) = "heading:" Then
        k = CLng(Val(Mid$(target, 9)))
        If k < 1 Then Exit Function
        ' 11 = a heading, 1 = counted from the beginning
        Set rng = ThisDocument.GoTo(11, 1, k)
    ElseIf Left$(lt, 5) = "page:" Then
        k = CLng(Val(Mid$(target, 6)))
        If k < 1 Then Exit Function
        Set rng = ThisDocument.GoTo(1, 1, k)
    ElseIf lt = "start" Then
        Set rng = ThisDocument.Range(0, 0)
    ElseIf lt = "end" Then
        Set rng = ThisDocument.Content
        rng.Collapse 0
    Else
        Select Case Resolve(target, nm, obj)
        Case 1
            Set rng = obj.Range
        Case 2
            Set rng = ThisDocument.Bookmarks(nm).Range
        End Select
        If rng Is Nothing Then
            Set tbl = DlFindTable(target)
            If Not tbl Is Nothing Then
                Set rng = tbl.Range
                rng.Collapse 1
            End If
        End If
    End If
    If rng Is Nothing Then Exit Function
    ThisDocument.Activate
    rng.Select
    ThisDocument.ActiveWindow.ScrollIntoView rng, True
    DhFocusDoc page
    DoGoto = True
    Exit Function
Fail:
End Function

Private Function Utf8File(ByVal path As String, ByVal s As String) As Boolean
    Dim b() As Byte, n As Long
    On Error GoTo Fail
    If Len(s) = 0 Then Exit Function
    ' 65001 = UTF-8
    n = WideCharToMultiByte(65001, 0, StrPtr(s), Len(s), 0, 0, 0, 0)
    If n < 1 Then Exit Function
    ReDim b(0 To n - 1)
    WideCharToMultiByte 65001, 0, StrPtr(s), Len(s), VarPtr(b(0)), n, 0, 0
    Utf8File = DhWriteBytes(path, b, n)
    Exit Function
Fail:
End Function

Private Function SafeName(ByVal s As String) As String
    Dim i As Long, c As String, r As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c Like "[A-Za-z0-9]" Then
            r = r & c
        Else
            r = r & "_"
        End If
        If Len(r) >= 24 Then Exit For
    Next i
    SafeName = r
End Function

' An empty paragraph of body text for what a page writes into the document: in the place of what it wrote there
' before under the same name (bm), else below the picture of the page, or at the end of the document.
Private Function OutPlace(ByVal page As Long, ByVal where As String, ByVal bm As String) As Object
    Dim rng As Object, pic As Object, i As Long, pr As Object, nx As Object
    On Error GoTo Fail
    If Len(bm) > 0 Then
        If ThisDocument.Bookmarks.Exists(bm) Then
            Set rng = ThisDocument.Bookmarks(bm).Range
            For i = rng.Tables.Count To 1 Step -1
                rng.Tables(i).Delete
            Next i
            If rng.End > rng.Start Then rng.Delete
            rng.Collapse 1
            rng.InsertParagraphBefore
            rng.Collapse 1
            GoTo Ready
        End If
    End If
    If where = "end" Then
        Set rng = ThisDocument.Content
        rng.InsertParagraphAfter
        Set rng = ThisDocument.Paragraphs(ThisDocument.Paragraphs.Count).Range
        rng.Collapse 1
    Else
        Set pic = DhPicture(page)
        If pic Is Nothing Then Exit Function
        Set pr = pic.Range.Paragraphs(1).Range
        ' a caption below the picture stays with the picture (-35 = the style of captions)
        Set nx = pr.Next(4, 1)
        If Not nx Is Nothing Then
            If nx.Paragraphs(1).Style = ThisDocument.Styles(-35) Then Set pr = nx.Paragraphs(1).Range
        End If
        If pr.End >= ThisDocument.Content.End Then
            pr.InsertParagraphAfter
            Set rng = ThisDocument.Paragraphs(ThisDocument.Paragraphs.Count).Range
            rng.Collapse 1
        Else
            Set rng = pr.Duplicate
            rng.Collapse 0
            rng.InsertParagraphBefore
            rng.Collapse 1
        End If
    End If
Ready:
    rng.Style = ThisDocument.Styles(-1)
    rng.ParagraphFormat.Reset
    rng.Font.Reset
    Set OutPlace = rng
    Exit Function
Fail:
End Function

' ---- HTML a page puts into the document
' What may arrive: text, tables, lists and formatting. Everything Word would run, load or follow while it reads
' the HTML is taken out first: scripts, frames, objects and forms; files named by src= or url(...); the fields
' and other marks of Word's own HTML (mso-..., tags with a prefix like w: or o:); and comments, which may hide
' such marks. A picture that is in the HTML itself (src="data:image/...") stays.

' The name of a tag in small letters ("" when the text is no tag); closing: it is an end tag.
Private Function TagName(ByVal piece As String, ByRef closing As Boolean) As String
    Dim p As Long, c As String, res As String
    closing = False
    p = 2
    If Mid$(piece, 2, 1) = "/" Then
        closing = True
        p = 3
    End If
    c = LCase$(Mid$(piece, p, 1))
    If Not ((c >= "a" And c <= "z") Or c = "!" Or c = "?") Then Exit Function
    Do While p <= Len(piece)
        c = LCase$(Mid$(piece, p, 1))
        If (c >= "a" And c <= "z") Or (c >= "0" And c <= "9") Or c = ":" Or c = "-" Or c = "!" Or c = "?" Or c = "[" Then
            res = res & c
        Else
            Exit Do
        End If
        p = p + 1
    Loop
    TagName = res
End Function

' Style rules without what loads a file or means something to Word alone.
Private Function SafeCss(ByVal t As String) As String
    t = Replace(t, "mso-", "x-mso-", 1, -1, vbTextCompare)
    t = Replace(t, "url(", "x-url(", 1, -1, vbTextCompare)
    t = Replace(t, "@import", "@x-import", 1, -1, vbTextCompare)
    t = Replace(t, "expression(", "x-expression(", 1, -1, vbTextCompare)
    SafeCss = t
End Function

' One tag without the attributes that load a file.
Private Function SafeTag(ByVal piece As String) As String
    Dim t As String, a As Variant, was As Long
    t = Replace(Replace(Replace(piece, vbTab, " "), vbCr, " "), vbLf, " ")
    ' "src = x" is "src=x"
    Do
        was = Len(t)
        t = Replace(Replace(t, " =", "="), "= ", "=")
    Loop While Len(t) < was
    t = SafeCss(t)
    t = Replace(t, "javascript:", "x-javascript:", 1, -1, vbTextCompare)
    t = Replace(t, "vbscript:", "x-vbscript:", 1, -1, vbTextCompare)
    t = Replace(t, "file:", "x-file:", 1, -1, vbTextCompare)
    For Each a In Array("src", "background", "data", "srcset", "poster", "lowsrc", "dynsrc", "codebase", "action", "longdesc", "usemap")
        t = Replace(t, CStr(a) & "=", "data-x-" & CStr(a) & "=", 1, -1, vbTextCompare)
    Next a
    t = Replace(t, "data-x-src=""data:image/", "src=""data:image/", 1, -1, vbTextCompare)
    t = Replace(t, "data-x-src='data:image/", "src='data:image/", 1, -1, vbTextCompare)
    SafeTag = t
End Function

Public Function DlSafeHtml(ByVal s As String) As String
    Dim res As String, i As Long, k As Long, e As Long, q As Long, piece As String, nm As String, closing As Boolean
    On Error GoTo Fail
    i = 1
    Do
        k = InStr(i, s, "<")
        If k = 0 Then
            res = res & Mid$(s, i)
            Exit Do
        End If
        res = res & Mid$(s, i, k - i)
        If Mid$(s, k, 4) = "<!--" Then
            e = InStr(k + 4, s, "-->")
            If e = 0 Then Exit Do
            i = e + 3
        Else
            e = InStr(k, s, ">")
            If e = 0 Then
                res = res & "&lt;" & Replace(Mid$(s, k + 1), "<", "&lt;")
                Exit Do
            End If
            piece = Mid$(s, k, e - k + 1)
            nm = TagName(piece, closing)
            If Len(nm) = 0 Then
                ' a "<" of the text, no tag
                res = res & "&lt;"
                i = k + 1
            Else
                i = e + 1
                Select Case nm
                    Case "script", "iframe", "object", "applet", "xml", "frameset", "noframes", "noscript", "title", "svg", "math", "template"
                        ' gone with what is in it
                        If Not closing Then
                            q = InStr(i, s, "</" & nm, vbTextCompare)
                            If q = 0 Then Exit Do
                            e = InStr(q, s, ">")
                            If e = 0 Then Exit Do
                            i = e + 1
                        End If
                    Case "style"
                        If Not closing Then
                            q = InStr(i, s, "</style", vbTextCompare)
                            If q = 0 Then Exit Do
                            e = InStr(q, s, ">")
                            If e = 0 Then Exit Do
                            res = res & "<style>" & Replace(SafeCss(Mid$(s, i, q - i)), "<", " ") & "</style>"
                            i = e + 1
                        End If
                    Case "embed", "link", "meta", "base", "frame", "param", "source", "track", "video", "audio", "form", "input", "button", "select", "option", "textarea", "html", "head", "body", "bgsound", "layer", "ilayer", "canvas", "portal", "area", "map"
                        ' the tag goes, what it holds stays
                    Case "img", "image", "picture"
                        ' only a picture that is in the HTML itself (Word makes an empty picture of any other)
                        piece = SafeTag(piece)
                        If nm = "img" Then
                            If InStr(1, piece, " src=""data:image/", vbTextCompare) > 0 Or InStr(1, piece, " src='data:image/", vbTextCompare) > 0 Then res = res & piece
                        End If
                    Case Else
                        If InStr(1, nm, ":", vbBinaryCompare) = 0 And Left$(nm, 1) <> "!" And Left$(nm, 1) <> "?" Then res = res & SafeTag(piece)
                End Select
            End If
        End If
    Loop
    DlSafeHtml = res
    Exit Function
Fail:
    DlSafeHtml = ""
End Function

' A page writes into the document: text, a table (rows Chr 30, cells Chr 31) or HTML, as real content of Word.
' With a name (outId), what the page wrote under that name before is replaced.
Private Function DoInsert(ByVal page As Long, ByVal kind As String, ByVal where As String, ByVal outId As String, ByVal style As String, ByVal payload As String, ByRef why As String) As Boolean
    Dim rng As Object, bm As String, rec As Object, st As Long, en As Long, rows() As String, cells() As String
    Dim r As Long, c As Long, cols As Long, lines() As String, tbl As Object, file As String, before As Long
    On Error GoTo Fail
    If Len(payload) > 2000000 Then
        why = "too much at once"
        Exit Function
    End If
    If where = "cursor" Then
        If kind <> "text" Then
            why = "only text can be put at the cursor"
            Exit Function
        End If
        If Not Application.ActiveDocument Is ThisDocument Then
            why = "the cursor is in another document"
            Exit Function
        End If
        Set rec = UndoBegin()
        Set rng = Application.Selection.Range
        rng.Text = VbText(payload)
        rng.Collapse 0
        rng.Select
        UndoEnd rec
        DoInsert = True
        DlPoke
        Exit Function
    End If
    If Len(outId) > 0 Then bm = "dh_" & page & "_" & SafeName(outId)
    Set rec = UndoBegin()
    Set rng = OutPlace(page, where, bm)
    If rng Is Nothing Then
        UndoEnd rec
        why = "no place for it in the document"
        Exit Function
    End If
    st = rng.Start
    If kind = "text" Then
        rng.InsertBefore VbText(payload)
        If Len(style) > 0 Then
            On Error Resume Next
            rng.Style = style
            On Error GoTo Fail
        End If
        en = rng.Paragraphs(rng.Paragraphs.Count).Range.End
    ElseIf kind = "table" Then
        rows = Split(payload, U30())
        If UBound(rows) < 0 Then
            UndoEnd rec
            why = "an empty table"
            Exit Function
        End If
        ReDim lines(0 To UBound(rows))
        For r = 0 To UBound(rows)
            cells = Split(rows(r), U31())
            If UBound(cells) + 1 > cols Then cols = UBound(cells) + 1
        Next r
        For r = 0 To UBound(rows)
            cells = Split(rows(r), U31())
            ReDim Preserve cells(0 To cols - 1)
            For c = 0 To cols - 1
                cells(c) = Replace(Replace(Replace(cells(c), vbTab, " "), vbCr, " "), vbLf, " ")
            Next c
            lines(r) = Join(cells, vbTab)
        Next r
        rng.InsertBefore Join(lines, vbCr)
        ' 1 = the cells are separated by tabs
        Set tbl = rng.ConvertToTable(1, UBound(rows) + 1, cols)
        On Error Resume Next
        tbl.Borders.Enable = True
        If Len(style) > 0 Then tbl.Style = style
        tbl.Rows(1).HeadingFormat = True
        tbl.Rows(1).Range.Font.Bold = True
        If Len(outId) > 0 Then tbl.Title = outId
        On Error GoTo Fail
        st = tbl.Range.Start
        en = tbl.Range.End
    ElseIf kind = "html" Then
        file = DhTempFile("dhins_" & page & ".html")
        If Len(file) = 0 Then GoTo Fail
        If Not Utf8File(file, "<!DOCTYPE html><html><head><meta charset=""utf-8""></head><body>" & DlSafeHtml(payload) & "</body></html>") Then GoTo Fail
        before = ThisDocument.Content.End
        rng.InsertFile file, "", False, False, False
        en = st + (ThisDocument.Content.End - before)
        If en <= st Then en = st + 1
    Else
        UndoEnd rec
        why = "unknown kind"
        Exit Function
    End If
    If Len(bm) > 0 Then
        If en > ThisDocument.Content.End Then en = ThisDocument.Content.End
        ThisDocument.Bookmarks.Add bm, ThisDocument.Range(st, en)
    End If
    UndoEnd rec
    DoInsert = True
    DlPoke
    Exit Function
Fail:
    why = "Word: " & Err.Description
    On Error Resume Next
    UndoEnd rec
End Function

' ---- the watches

Public Sub DlPoke()
    Dim i As Long
    For i = 1 To mWN
        mWDue(i) = True
    Next i
End Sub

' The watches of page n end (its view is gone or loads anew).
Public Sub DlDrop(ByVal n As Long)
    Dim i As Long
    On Error Resume Next
    For i = 1 To mWN
        If mWPage(i) = n Then
            If mWKind(i) = "sel" Then mSelN = mSelN - 1
            mWPage(i) = 0
            mWLast(i) = ""
            Set mWObj(i) = Nothing
        End If
    Next i
    Do While mWN > 0
        If mWPage(mWN) <> 0 Then Exit Do
        mWN = mWN - 1
    Loop
    If mSelN < 0 Then mSelN = 0
End Sub

Private Sub Unwatch(ByVal page As Long, ByVal id As String)
    Dim i As Long
    For i = 1 To mWN
        If mWPage(i) = page And mWId(i) = id Then
            If mWKind(i) = "sel" Then mSelN = mSelN - 1
            mWPage(i) = 0
            mWLast(i) = ""
            Set mWObj(i) = Nothing
        End If
    Next i
End Sub

Private Function AddWatch(ByVal page As Long, ByVal id As String, ByVal kind As String, ByVal key As String) As Long
    Dim i As Long, slot As Long
    For i = 1 To mWN
        If mWPage(i) = 0 And slot = 0 Then slot = i
    Next i
    If slot = 0 Then
        If mWN >= W_MAX Then Exit Function
        mWN = mWN + 1
        slot = mWN
    End If
    mWPage(slot) = page
    mWId(slot) = id
    mWKind(slot) = kind
    mWKey(slot) = key
    mWLast(slot) = ""
    mWHas(slot) = False
    mWAt(slot) = 0
    mWCost(slot) = 0
    mWSlow(slot) = 0
    mWDue(slot) = True
    Set mWObj(slot) = Nothing
    If kind = "sel" Then mSelN = mSelN + 1
    AddWatch = slot
End Function

' Looks at what watch i watches and tells its page when it changed.
Private Sub Look(ByVal i As Long)
    Dim v As String, ok As Boolean, t0 As Double, found As Boolean, nm As String
    On Error Resume Next
    t0 = DhNowMs()
    Select Case mWKind(i)
    Case "v"
        ' a content control is found once and asked again; when it is gone, the key is looked up anew
        If Not mWObj(i) Is Nothing Then
            v = CcText(mWObj(i), ok)
            If Not ok Then Set mWObj(i) = Nothing
        End If
        If mWObj(i) Is Nothing Then
            If Resolve(mWKey(i), nm, mWObj(i)) = 1 Then
                v = CcText(mWObj(i), found)
            Else
                Set mWObj(i) = Nothing
                v = DlGet(mWKey(i), found)
            End If
            v = IIf(found, "1", "0") & U31() & v
        Else
            v = "1" & U31() & v
        End If
    Case "t"
        ok = False
        If Not mWObj(i) Is Nothing Then v = DlTable(mWObj(i), ok)
        If Not ok Then
            Set mWObj(i) = Nothing
            Set mWObj(i) = DlFindTable(mWKey(i))
            If Not mWObj(i) Is Nothing Then v = DlTable(mWObj(i), ok)
        End If
        v = IIf(ok, "1", "0") & U31() & v
    Case "h"
        v = DlHeadings()
    Case "s"
        v = DlStats()
    Case Else
        Exit Sub
    End Select
    mWAt(i) = DhNowMs()
    mWCost(i) = mWAt(i) - t0
    mWDue(i) = False
    If DocLen() <> mWLen(i) Then mWSlow(i) = mWCost(i)
    mWLen(i) = DocLen()
    If v <> mWLast(i) Or Not mWHas(i) Then
        mWLast(i) = v
        mWHas(i) = True
        DhPost mWPage(i), "w" & U31() & mWId(i) & U31() & v
    End If
    DhPerfAdd 2, t0
End Sub

' How long the text of the document is (characters). Asked of Word at most every 100 ms.
Private Function DocLen() As Long
    Dim t As Double
    On Error Resume Next
    t = DhNowMs()
    If mLenAt = 0 Or t - mLenAt > 100 Then
        mLen = ThisDocument.Content.StoryLength
        mLenAt = t
    End If
    DocLen = mLen
End Function

' Something was typed. What the page follows at the place of the cursor is looked at with the next beat, in
' place of waiting for its turn: the content control the cursor is in, the tables when it is in a table, and
' what is no content control (a bookmark, whose text the typing may have changed).
Private Sub Typed()
    Dim sel As Object, cc As Object, id As String, inTable As Boolean, i As Long
    On Error Resume Next
    Set sel = ThisDocument.ActiveWindow.Selection
    If sel Is Nothing Then Exit Sub
    Set cc = sel.Range.ParentContentControl
    If Not cc Is Nothing Then id = CStr(cc.id)
    ' 12 = the cursor is in a table
    inTable = CBool(sel.Information(12))
    For i = 1 To mWN
        If mWPage(i) > 0 Then
            Select Case mWKind(i)
            Case "v"
                If mWObj(i) Is Nothing Then
                    mWDue(i) = True
                ElseIf Len(id) > 0 Then
                    If CStr(mWObj(i).id) = id Then mWDue(i) = True
                End If
            Case "t"
                If inTable Then mWDue(i) = True
            End Select
        End If
    Next i
End Sub

' Called with every beat of the timer: the watches are looked at in turns. A watch is looked at again after a
' quarter of a second while the person works in Word, after two seconds while nothing happens - and never
' sooner than forty times what looking at it costs, so that a large table or the count of a long document
' cannot hold Word up. Pages that are not on the screen wait.
Public Sub DlFeed()
    Dim t As Double, i As Long, tries As Long, gap As Double, need As Double, spent As Double, ago As Double
    On Error Resume Next
    If mWN = 0 Then Exit Sub
    t = DhNowMs()
    If t - mFeedAt < 30 Then Exit Sub
    mFeedAt = t
    ago = DhInputAgo()
    If ago < 2500# Then
        gap = 250
    Else
        gap = 2000
    End If
    If DocLen() <> mFeedLen Then
        ' the text became longer or shorter: something was typed, pasted or removed
        mFeedLen = DocLen()
        Typed
    End If
    For tries = 1 To mWN
        mWNext = mWNext + 1
        If mWNext > mWN Then mWNext = 1
        i = mWNext
        If mWPage(i) > 0 And mWKind(i) <> "sel" Then
            If DhShown(mWPage(i)) Then
                need = mWCost(i) * 40
                If need < gap Then need = gap
                If mWDue(i) Then need = mWCost(i) * 8
                If mWHas(i) And Not mWDue(i) Then
                    If mWKind(i) = "s" Or mWKind(i) = "h" Then
                        ' The counts and the headings of a long document take Word a while (it reads all of
                        ' the text). While the text is as long as at the last look they are asked for rarely;
                        ' once it has changed, a look that takes long waits until the person pauses.
                        If DocLen() = mWLen(i) Then
                            If need < IIf(mWKind(i) = "s", 15000, 2000) Then need = IIf(mWKind(i) = "s", 15000, 2000)
                        ElseIf ago < 700# Then
                            ' (the counts always wait for a pause: the first count after a change of a long
                            ' document takes Word some hundred milliseconds, and nobody reads them while typing)
                            If mWKind(i) = "s" Or mWSlow(i) > 25 Then need = t - mWAt(i) + 1
                        End If
                    End If
                End If
                If t - mWAt(i) >= need Or Not mWHas(i) Then
                    Look i
                    spent = DhNowMs() - t
                    If spent > 3 Then Exit For
                End If
            End If
        End If
    Next tries
End Sub

' A message of page n for the document.
Public Sub DlMsg(ByVal page As Long, ByVal c As String, ByVal a As String)
    Dim p() As String, id As String, v As String, found As Boolean, ok As Boolean, why As String
    Dim tbl As Object, slot As Long, st As Long, en As Long, t0 As Double
    On Error GoTo Fail
    p = Split(a, U31())
    If UBound(p) < 0 Then
        ReDim p(0 To 0)
    End If
    id = p(0)
    t0 = DhNowMs()
    Select Case c
    Case "wd.get"
        v = DlGet(Arg(p, 1), found)
        Reply page, id, True, IIf(found, "1", "0") & U31() & v
    Case "wd.set"
        ok = DlSet(Arg(p, 1), Rest(p, 2), why)
        Reply page, id, ok, why
        DhPerfAdd 3, t0
    Case "wd.watch"
        ' id of the watch, kind, key
        Unwatch page, id
        slot = AddWatch(page, id, Arg(p, 1), Arg(p, 2))
        If slot > 0 Then
            If Arg(p, 1) = "sel" Then
                DlSelection
            Else
                Look slot
            End If
        End If
    Case "wd.unwatch"
        Unwatch page, id
    Case "wd.table"
        Set tbl = DlFindTable(Arg(p, 1))
        If tbl Is Nothing Then
            Reply page, id, True, "0" & U31()
        Else
            v = DlTable(tbl, ok)
            Reply page, id, True, IIf(ok, "1", "0") & U31() & v
        End If
    Case "wd.setcell"
        ok = SetCell(Arg(p, 1), CLng(Val(Arg(p, 2))), CLng(Val(Arg(p, 3))), Rest(p, 4), why)
        Reply page, id, ok, why
        DhPerfAdd 3, t0
    Case "wd.addrow"
        ok = AddRow(Arg(p, 1), p, 2, why)
        Reply page, id, ok, why
        DhPerfAdd 3, t0
    Case "wd.headings"
        Reply page, id, True, DlHeadings()
    Case "wd.stats"
        Reply page, id, True, DlStats()
    Case "wd.sel"
        v = SelText(st, en, ok)
        Reply page, id, ok, st & U31() & en & U31() & v
    Case "wd.goto"
        Reply page, id, DoGoto(page, Arg(p, 1)), ""
    Case "wd.insert"
        ' kind, where, name, style, what
        ok = DoInsert(page, Arg(p, 1), Arg(p, 2), Arg(p, 3), Arg(p, 4), Rest(p, 5), why)
        Reply page, id, ok, why
        DhPerfAdd 3, t0
    Case "wd.state"
        v = Rest(p, 1)
        If Len(v) > 65000 Then
            Reply page, id, False, "the state of a page holds 65000 characters at most"
        Else
            why = ""
            ok = SaveState(page, v, why)
            Reply page, id, ok, why
        End If
    Case "wd.resize"
        Reply page, id, DhResize(page, Val(Arg(p, 1))), ""
    Case "wd.theme"
        Reply page, id, True, DlTheme(True)
    Case "wd.focus"
        DhFocusDoc page
    Case "wd.toggle"
        DocHtml_Toggle
    End Select
    Exit Sub
Fail:
    On Error Resume Next
    If Len(id) > 0 Then Reply page, id, False, "Word: " & Err.Description
End Sub

' What a page keeps in the document (it travels with the file and comes back when the document is opened).
Private Function SaveState(ByVal page As Long, ByVal v As String, ByRef why As String) As Boolean
    Dim nm As String, cur As String, has As Boolean
    On Error GoTo Fail
    nm = "dochtml_state_" & page
    has = VarGet(nm, cur)
    If has And cur = v Then
        SaveState = True
        Exit Function
    End If
    If Len(v) = 0 Then
        If has Then ThisDocument.Variables(nm).Delete
    ElseIf has Then
        ThisDocument.Variables(nm).value = v
    Else
        ThisDocument.Variables.Add nm, v
    End If
    SaveState = True
    Exit Function
Fail:
    why = "Word: " & Err.Description
End Function

' For tests: how many watches there are, and what each costs to look at (ms).
Public Function DocHtml_Watches() As String
    Dim i As Long, s As String
    On Error Resume Next
    For i = 1 To mWN
        If mWPage(i) > 0 Then s = s & mWPage(i) & " " & mWKind(i) & " " & mWKey(i) & " cost=" & Trim$(Str$(Round(mWCost(i), 3))) & vbLf
    Next i
    DocHtml_Watches = s
End Function

#End If
