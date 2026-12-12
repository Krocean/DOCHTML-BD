' DOCHTML-BD: live HTML in a Word document, for Word on Windows and Word for Mac.
' Built on the ideas and the WebView2 host of PPHTML-BD and XLHTML-BD (https://github.com/Krocean, MIT License).
' The shell call on a Mac (popen in libc) is the technique of VBA-Web (https://github.com/VBA-tools/VBA-Web, MIT).

Option Explicit

' ---------------------------------------------------------------------------
'  What is in the document
'
'  - In the text: a picture whose title is htmlArea1, htmlArea2, ... It is the still picture of page 1, 2, ...
'    It is what a Word without macros, Word on the web, a phone, a printer and a PDF show.
'  - A custom XML part (root element in the namespace urn:dochtml:1) with every page and its files:
'       <page n title cw ch bg kind hash entry mode/>   one per page (the pages come first)
'       <use p>v|name</use>                             what of the document page p reads (for a browser)
'       <asset name="bridge">base64</asset>             the script that gives a page its "word" object
'       <file p path blob bytes/>                       a file of page p; its bytes are the blob with that id
'       <blob id bytes>base64</blob>                    the bytes (one blob may serve several files)
'
'  What this code does
'
'  - Windows: the page runs in the document. A browser view (Edge WebView2) sits exactly over the picture and
'    follows it when the document is scrolled, zoomed or edited. The page and the document are linked both ways
'    (modDocLink): the page reads and watches content controls, bookmarks, tables, headings; what it writes
'    lands in the document. When the document is saved or printed, the still picture becomes what the page
'    shows then, so paper and PDF carry the page as it is. Without WebView2 a double click on the picture opens
'    the page in the PC's browser.
'  - Mac: Word for Mac has no browser view for VBA. A double click on the picture (or the macro DocHtml_Open)
'    writes the page's files to a temporary folder and opens the page in the Mac's browser, with the values the
'    document has; while the document is open, changes are passed on to that page.
'  This code changes the document only when a page in it asks for it (window.word), and when it renews a still
'  picture; never anything else. It changes no setting of Word or of the computer.
' ---------------------------------------------------------------------------

Public Const DH_VERSION As String = "0.1.0"
Private Const DH_NS As String = "urn:dochtml:1"
Private Const DH_AREA As String = "htmlarea"
Private Const DH_MARK As String = "dochtml.ok"

Private Const MSG_PAUSE_KO As String = "HTML {BE14}{B85D} {BA48}{CDA4} - {ADF8}{B9BC}{C744} {C62E}{AE30}{AC70}{B098} {D06C}{AE30}{B97C} {BC14}{AFBC} {B4A4} {B2E4}{B978} {ACF3}{C744} {B204}{B974}{BA74} {B2E4}{C2DC} {C2E4}{D589}{B429}{B2C8}{B2E4}"
Private Const MSG_PAUSE_EN As String = "HTML blocks paused - move or resize the picture, then click elsewhere to run them again"
Private Const MSG_OPENFAIL_KO As String = "HTML {BE14}{B85D}{C744} {C5F4}{C9C0} {BABB}{D588}{C2B5}{B2C8}{B2E4}."
Private Const MSG_OPENFAIL_EN As String = "The HTML block could not be opened."
Private Const MSG_NODATA_KO As String = "{C774} {BB38}{C11C}{C5D0}{B294} HTML {BE14}{B85D}{C774} {B4E4}{C5B4} {C788}{C9C0} {C54A}{C2B5}{B2C8}{B2E4}."
Private Const MSG_NODATA_EN As String = "This document holds no HTML block."
Private Const MSG_HINT_KO As String = "{B450} {BC88} {B204}{B974}{BA74} {C774} HTML {BE14}{B85D}{C774} {BE0C}{B77C}{C6B0}{C800}{C5D0}{C11C} {C5F4}{B9BD}{B2C8}{B2E4}"
Private Const MSG_HINT_EN As String = "Double-click to open this HTML block in the browser"
Private Const MSG_MACPAUSE_KO As String = "Mac {C5D0}{C11C}{B294} {D398}{C774}{C9C0}{AC00} {BB38}{C11C} {C548}{C5D0}{C11C} {B3CC}{C9C0} {C54A}{C2B5}{B2C8}{B2E4}. [{BE0C}{B77C}{C6B0}{C800}{B85C} {C5F4}{AE30}]{B97C} {B204}{B974}{C138}{C694}."
Private Const MSG_MACPAUSE_EN As String = "On a Mac the pages do not run in the document: use Open in browser."

' ---- the pages (both systems)
Private mLoaded As Boolean, mCount As Long, mDocId As String, mOptions As String
Private mHas() As Boolean, mTitle() As String, mCw() As Long, mCh() As Long, mBg() As Long
Private mEntry() As String, mKind() As String, mHash() As String, mFolder() As String, mMode() As String
Private mDec(0 To 255) As Long, mDecReady As Boolean
Private mLog As String
Private mRoot As String
Private mEvents As clsDhEvents
' how often this code was started by the document and what Word has told it since (DocHtml_Check shows them):
' 0 = starts, 1 = changes of the selection, 2 = double clicks, 3 = other events
Private mEvN(0 To 3) As Long
Private mResume As Boolean
' the pages that were opened in a browser: the values of the document are written again when they change
Private mSnapOn() As Boolean, mSnapSig() As String, mSnapAny As Boolean, mSnapAt As Single

#If Mac Then

Private Declare PtrSafe Function dh_popen Lib "/usr/lib/libc.dylib" Alias "popen" (ByVal command As String, ByVal mode As String) As LongPtr
Private Declare PtrSafe Function dh_pclose Lib "/usr/lib/libc.dylib" Alias "pclose" (ByVal stream As LongPtr) As Long

#Else

Public Type RECT_T
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Type POINT_T
    x As Long
    y As Long
End Type

Public Type LASTINPUT_T
    cbSize As Long
    dwTime As Long
End Type

Public Type GUID_T
    d1 As Long
    d2 As Integer
    d3 As Integer
    d4(0 To 7) As Byte
End Type

Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hParent As LongPtr, ByVal hAfter As LongPtr, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hWnd As LongPtr, ByRef rc As RECT_T) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef rc As RECT_T) As Long
Private Declare PtrSafe Function ScreenToClient Lib "user32" (ByVal hWnd As LongPtr, ByRef pt As POINT_T) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hAfter As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function SetParent Lib "user32" (ByVal hWndChild As LongPtr, ByVal hWndNewParent As LongPtr) As LongPtr
Private Declare PtrSafe Function SetFocusApi Lib "user32" Alias "SetFocus" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, ByVal dwStyle As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare PtrSafe Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function SetThreadDpiAwarenessContext Lib "user32" (ByVal ctx As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowDpiAwarenessContext Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function CreateDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function DeleteFileW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
Private Declare PtrSafe Function GetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpBuffer As LongPtr, ByVal nSize As Long) As Long
Private Declare PtrSafe Function ShellExecuteW Lib "shell32" (ByVal hWnd As LongPtr, ByVal lpOperation As LongPtr, ByVal lpFile As LongPtr, ByVal lpParameters As LongPtr, ByVal lpDirectory As LongPtr, ByVal nShowCmd As Long) As LongPtr
Private Declare PtrSafe Function UrlCreateFromPathW Lib "shlwapi" (ByVal pszPath As LongPtr, ByVal pszUrl As LongPtr, ByRef pcchUrl As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef c As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef c As Currency) As Long
Private Declare PtrSafe Function GetLastInputInfo Lib "user32" (ByRef li As LASTINPUT_T) As Long
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
Private Declare PtrSafe Function CryptStringToBinaryW Lib "crypt32" (ByVal pszString As LongPtr, ByVal cchString As Long, ByVal dwFlags As Long, ByVal pbBinary As LongPtr, ByRef pcbBinary As Long, ByVal pdwSkip As LongPtr, ByVal pdwFlags As LongPtr) As Long

Private Const DH_TOKEN As String = "DocHtmlHost_7A31"
Private Const DH_HOST_TLD As String = ".dochtml.example"

' the script every page gets before its own scripts: says when the page has loaded, passes script errors on
Private Const READY_JS1 As String = "(function(){if(window.top!==window)return;var d=0,s=function(c,a){try{window.chrome.webview.postMessage(c+""\n""+(a||""""))}catch(e){}};var r=function(){if(d)return;d=1;s(""ready"",String(window.innerWidth))};var k=function(){setTimeout(r,2500)};"
Private Const READY_JS2 As String = "if(document.readyState===""complete""){r()}else{window.addEventListener(""load"",r);if(document.readyState===""loading""){document.addEventListener(""DOMContentLoaded"",k)}else{k()}}"
Private Const READY_JS3 As String = "window.addEventListener(""error"",function(e){s(""err"",(e&&e.message?e.message:""error"")+"" @""+(e&&e.filename?e.filename:"""")+"":""+(e&&e.lineno?e.lineno:0))});window.addEventListener(""unhandledrejection"",function(e){s(""err"",""promise: ""+(e&&e.reason&&e.reason.message?e.reason.message:String(e&&e.reason)))});})();"

' ---- the views (Windows)
Private mUp As Boolean                  ' the engine runs and the arrays below exist
Private mPaused As Boolean              ' the live pages are switched off (the pictures can be moved and resized)
Private mEngineBad As Boolean           ' WebView2 cannot be used on this PC
Private mBusy As Boolean, mStopAsked As Boolean
Private mTop As LongPtr                 ' the window of the document on the desktop
Private mPaneN As Long, mPane(1 To 4) As LongPtr    ' the windows the text is drawn in (two when the window is split)
Private mBox() As LongPtr               ' container window of each page
Private mBoxHost() As LongPtr           ' ... and the text window it is a child of
Private mState() As Long                ' 0 not started, 1 loading, 2 loaded, -1 cannot be shown
Private mShown() As Boolean, mWarm() As Boolean, mWarmAt() As Single, mSince() As Single
Private mFx() As Long, mFy() As Long, mFw() As Long, mFh() As Long      ' the whole page, in pixels of its host
Private mVx() As Long, mVy() As Long, mVw() As Long, mVh() As Long      ' the part of it the window shows
Private mZoomF() As Double
Private mErr() As String
' the picture of each page: the picture, its place in the text, its width in points, whether it was on the
' screen at the last full look and where (screen pixels)
Private mIls() As Object, mRng() As Object, mPtW() As Single, mPtH() As Single
Private mOn() As Boolean, mSx() As Long, mSy() As Long, mSw() As Long, mSh() As Long
' ... whether it is in the main text (not in a header, a text box, a footnote), and a point of the screen
' that was on its visible part at the last full look
Private mMain() As Boolean, mCx() As Long, mCy() As Long
' ... and the text the window showed (each + 1) when Word last had no place for the picture next to it
Private mMissA() As Long, mMissB() As Long
' what of the text the window showed at the last full look (characters of the main text)
Private mSpanOk As Boolean, mSpanA As Long, mSpanB As Long
' ... and the character at the top left corner of its first text window
Private mTopA As Long
Private mAreaN As Long, mScanAt As Single, mCheckAt As Single, mScanGap As Single, mScanned As Boolean
Private mFastWin As Object, mFastOk As Boolean, mFastAt As Double, mFastRc As RECT_T
Private mTick As LongPtr, mTickMs As Long, mMoved As Boolean, mMovedAt As Single
Private mTicks As Long
Private mBridgeJs As String, mBridgeRead As Boolean
' the still pictures: what each page showed when its picture was last renewed
Private mPicSig() As String, mPicSets As Long
' how long the work takes, in milliseconds (0 a beat of the timer, 1 a full look, 2 a look at the document
' for the pages, 3 a write of a page)
Private mPfFreq As Currency, mPfT0 As Currency
Private mPfN(0 To 3) As Long, mPfSum(0 To 3) As Double, mPfMax(0 To 3) As Double
Private mFakeOn As Boolean, mFakeAgo As Double  ' for tests: the answer of InputAgo

#End If

' =========================================================================== entry points (both systems)

Public Sub AutoOpen()
    DocHtml_Start
End Sub

Public Sub AutoClose()
    DhClosing
End Sub

' The events of Word (clsDhEvents). Every way into this code asks for them: a document whose opening did not
' run this code (macros allowed only afterwards) still answers a double click once a macro of it was run.
Private Sub Hook()
    On Error Resume Next
    If mEvents Is Nothing Then
        Set mEvents = New clsDhEvents
        Set mEvents.App = Application
    End If
End Sub

Public Sub DocHtml_Start()
    On Error Resume Next
    mEvN(0) = mEvN(0) + 1
    If Not LoadData() Then Exit Sub
    Hook
#If Mac Then
    StartNote
#Else
    CleanCache
    DhSync "start"
#End If
End Sub

Public Sub DocHtml_Stop()
#If Mac Then
#Else
    On Error Resume Next
    If mBusy Then
        mStopAsked = True
    Else
        DhDown
    End If
#End If
End Sub

' Opens a page in the browser of this computer: the page of the selected picture, or the first one.
Public Sub DocHtml_Open()
    Dim n As Long
    On Error Resume Next
    If Not LoadData() Then
        MsgBox Msg(MSG_NODATA_KO, MSG_NODATA_EN), vbInformation, "doc-html"
        Exit Sub
    End If
    Hook
    n = PageOfSelection()
    Err.Clear
    If n < 1 Or n > mCount Then n = FirstPage()
    OpenInBrowser n
End Sub

' Windows: switches the live pages off (the pictures can be moved and resized) and on again.
Public Sub DocHtml_Toggle()
#If Mac Then
#Else
    On Error Resume Next
    mPaused = Not mPaused
    If mPaused Then
        HideAll
        StopTick
        Application.StatusBar = Msg(MSG_PAUSE_KO, MSG_PAUSE_EN)
    Else
        Application.StatusBar = ""
        DhSync "resume"
    End If
#End If
End Sub

' The buttons of the tab "HTML" this document adds to the ribbon of Word (customUI/customUI.xml). They need no
' event of Word: they also work in a document whose opening did not start this code.
Public Sub DocHtml_RibbonOpen(Optional ByVal control As Object)
    LogIt "ribbon: open in browser"
    DocHtml_Open
End Sub

Public Sub DocHtml_RibbonToggle(Optional ByVal control As Object)
#If Mac Then
    MsgBox Msg(MSG_MACPAUSE_KO, MSG_MACPAUSE_EN), vbInformation, "doc-html"
#Else
    LogIt "ribbon: pause / run"
    Hook
    DocHtml_Toggle
#End If
End Sub

Public Sub DocHtml_RibbonCheck(Optional ByVal control As Object)
    LogIt "ribbon: check"
    DocHtml_Check
End Sub

Public Function DocHtml_Version() As String
    DocHtml_Version = DH_VERSION
End Function

' Events of the application arrive here (clsDhEvents).
Public Sub DhEvent(ByVal why As String)
    On Error Resume Next
    If why = "select" Then
        mEvN(1) = mEvN(1) + 1
    Else
        mEvN(3) = mEvN(3) + 1
    End If
    If mSnapAny Then SnapRefresh False
#If Mac Then
#Else
    ' The document is closing (or the person has not yet said whether it may): nothing starts again, or a timer
    ' of this code would outlive the code. Only when the person goes on working - the selection changes - the
    ' closing was called off and the pages come back.
    If mResume And why <> "select" Then Exit Sub
    If why = "select" Then
        If mPaused Then
            ' the pictures were shown for moving and resizing: the person has moved on, the pages come back
            If PageOfSelection() = 0 Then
                mPaused = False
                Application.StatusBar = ""
                DhSync "resume"
            End If
            Exit Sub
        End If
        If mUp Then DlSelection
        If Not mResume Then Exit Sub
    End If
    If mPaused Then Exit Sub
    DhSync why
#End If
End Sub

' A double click in the document (clsDhEvents). True when it was on the picture of a page and the page was
' opened in the browser: a Mac, and a Windows PC that cannot show the page in the document.
Public Function DhDoubleClick() As Boolean
    Dim n As Long
    On Error Resume Next
    mEvN(2) = mEvN(2) + 1
    If Not LoadData() Then Exit Function
    n = PageAtClick()
#If Mac Then
    If n < 1 Or n > mCount Then
        ' a second look once Word has done what a double click does (it selects the picture)
        Application.OnTime Now + TimeSerial(0, 0, 1), "DhAfterDoubleClick"
        Exit Function
    End If
    LogIt "double click: page " & n
    OpenInBrowser n
    DhDoubleClick = True
#Else
    If n < 1 Or n > mCount Then Exit Function
    If mPaused Then Exit Function
    If mEngineBad Then
        OpenInBrowser n
        DhDoubleClick = True
    ElseIf mUp Then
        If mState(n) < 0 Then
            OpenInBrowser n
            DhDoubleClick = True
        End If
    End If
#End If
End Function

' A Mac, a moment after a double click that was not on a selected picture: Word has selected what was clicked.
Public Sub DhAfterDoubleClick()
#If Mac Then
    Dim n As Long
    On Error Resume Next
    If Not LoadData() Then Exit Sub
    n = PageOfSelection()
    If n < 1 Or n > mCount Then Exit Sub
    LogIt "double click: page " & n & " (seen after the click)"
    OpenInBrowser n
#End If
End Sub

' The document is about to be saved or printed (clsDhEvents): the still pictures become what the pages show.
Public Sub DhBeforeSave()
#If Mac Then
#Else
    On Error Resume Next
    ' a document that saves itself all the time (AutoSave) is left alone here; its pictures follow at printing
    If AutoSaves() Then Exit Sub
    PicApply
#End If
End Sub

Public Sub DhBeforePrint()
#If Mac Then
#Else
    Dim was As Boolean
    On Error Resume Next
    was = ThisDocument.Saved
    If PicApply() > 0 Then
        ' printing alone does not make a document one that has to be saved
        If was Then ThisDocument.Saved = True
    End If
#End If
End Sub

Public Sub DhClosing()
#If Mac Then
#Else
    On Error Resume Next
    ' The person may still cancel the closing: the next change of the selection brings the pages back.
    mResume = True
    If mBusy Then
        mStopAsked = True
    Else
        DhDown
    End If
#End If
End Sub

' =========================================================================== the pages (both systems)

Private Function Sep() As String
    Sep = Application.PathSeparator
End Function

Public Sub LogIt(ByVal s As String)
    On Error Resume Next
    mLog = mLog & Format$(Now, "hh:nn:ss") & " " & s & vbLf
    If Len(mLog) > 12000 Then mLog = Mid$(mLog, 4000)
End Sub

' Text in which {XXXX} stands for the character with that code (the source of this project is plain ASCII).
Private Function U(ByVal s As String) As String
    Dim i As Long, r As String, c As String
    On Error Resume Next
    i = 1
    Do While i <= Len(s)
        c = Mid$(s, i, 1)
        If c = "{" And Mid$(s, i + 5, 1) = "}" Then
            r = r & ChrW$(CLng("&H" & Mid$(s, i + 1, 4)))
            i = i + 6
        Else
            r = r & c
            i = i + 1
        End If
    Loop
    U = r
End Function

' The Korean text in a Korean Word, the English one elsewhere.
Private Function Msg(ByVal ko As String, ByVal en As String) As String
    Dim id As Long
    On Error Resume Next
    id = Application.Language
    If id = 1042 Then
        Msg = U(ko)
    Else
        Msg = en
    End If
End Function

' The custom XML part with the pages (Nothing when the document has none).
Public Function DhPart() As Object
    Dim parts As Object
    On Error Resume Next
    Set parts = ThisDocument.CustomXMLParts.SelectByNamespace(DH_NS)
    If parts Is Nothing Then Exit Function
    If parts.Count < 1 Then Exit Function
    Set DhPart = parts.Item(1)
End Function

Public Function DhAttr(ByVal node As Object, ByVal nm As String) As String
    Dim a As Object
    On Error Resume Next
    For Each a In node.Attributes
        If a.BaseName = nm Then
            DhAttr = a.Text
            Exit Function
        End If
    Next a
End Function

Private Function HexColor(ByVal s As String) As Long
    On Error GoTo Fail
    If Len(s) = 7 And Left$(s, 1) = "#" Then
        HexColor = RGB(CLng("&H" & Mid$(s, 2, 2)), CLng("&H" & Mid$(s, 4, 2)), CLng("&H" & Mid$(s, 6, 2)))
        Exit Function
    End If
Fail:
    HexColor = RGB(255, 255, 255)
End Function

Private Function LoadData() As Boolean
    Dim part As Object, root As Object, node As Object, n As Long, cnt As Long
    If mLoaded Then
        LoadData = (mCount > 0)
        Exit Function
    End If
    On Error GoTo Fail
    Set part = DhPart()
    If part Is Nothing Then GoTo Fail
    Set root = part.DocumentElement
    mDocId = DhAttr(root, "id")
    mOptions = DhAttr(root, "options")
    cnt = CLng(Val(DhAttr(root, "pages")))
    If cnt < 1 Or cnt > 500 Then GoTo Fail
    ReDim mHas(1 To cnt)
    ReDim mTitle(1 To cnt)
    ReDim mCw(1 To cnt)
    ReDim mCh(1 To cnt)
    ReDim mBg(1 To cnt)
    ReDim mEntry(1 To cnt)
    ReDim mKind(1 To cnt)
    ReDim mHash(1 To cnt)
    ReDim mFolder(1 To cnt)
    ReDim mMode(1 To cnt)
    ReDim mSnapOn(1 To cnt)
    ReDim mSnapSig(1 To cnt)
    For Each node In root.ChildNodes
        ' the pages come first: the rest (the files, megabytes of them) is not looked at here
        If node.BaseName <> "page" Then Exit For
        n = CLng(Val(DhAttr(node, "n")))
        If n >= 1 And n <= cnt Then
            mHas(n) = True
            mTitle(n) = DhAttr(node, "title")
            mCw(n) = CLng(Val(DhAttr(node, "cw")))
            mCh(n) = CLng(Val(DhAttr(node, "ch")))
            mBg(n) = HexColor(DhAttr(node, "bg"))
            mKind(n) = DhAttr(node, "kind")
            mHash(n) = DhAttr(node, "hash")
            mEntry(n) = DhAttr(node, "entry")
            mMode(n) = DhAttr(node, "mode")
            If mCw(n) < 100 Then mCw(n) = 960
            If mCh(n) < 50 Then mCh(n) = 540
            If Len(mEntry(n)) = 0 Then mHas(n) = False
        End If
    Next node
    mCount = cnt
    mLoaded = True
    LoadData = True
    Exit Function
Fail:
    mLoaded = True
    mCount = 0
End Function

Public Function DhCount() As Long
    If LoadData() Then DhCount = mCount
End Function

Public Function DhOption(ByVal key As String) As Boolean
    DhOption = (InStr(1, ";" & mOptions & ";", ";" & key & ";", vbTextCompare) > 0)
End Function

' How page n is laid out: "canvas" (a fixed drawing that is scaled) or "fluid" (as wide as its place in the text).
Public Function DhMode(ByVal n As Long) As String
    On Error Resume Next
    DhMode = "canvas"
    If Not LoadData() Then Exit Function
    If n >= 1 And n <= mCount Then
        If Len(mMode(n)) > 0 Then DhMode = mMode(n)
    End If
End Function

' The path of a working file of this code ("" when there is no folder for it).
Public Function DhTempFile(ByVal leaf As String) As String
    Dim r As String
    On Error Resume Next
    r = CacheRoot()
    If Len(r) > 0 Then DhTempFile = r & Sep() & leaf
End Function

Private Function FirstPage() As Long
    Dim n As Long
    For n = 1 To mCount
        If mHas(n) Then
            FirstPage = n
            Exit Function
        End If
    Next n
End Function

' The number of the page a picture title names ("htmlArea3" -> 3), 0 when it names none.
Private Function AreaPage(ByVal nm As String) As Long
    Dim n As Long
    If LCase$(Left$(nm, Len(DH_AREA))) <> DH_AREA Then Exit Function
    n = CLng(Val(Mid$(nm, Len(DH_AREA) + 1)))
    If n >= 1 And n <= mCount Then
        If mHas(n) Then AreaPage = n
    End If
End Function

' The page whose picture is selected in this document (0 when the selection is something else).
Private Function PageOfSelection() As Long
    Dim sel As Object, r As Object, t As Long
    On Error GoTo Fail
    If Not Application.ActiveDocument Is ThisDocument Then Exit Function
    Set sel = Application.Selection
    t = sel.Type
    If t = 7 Then
        ' 7 = an inline picture is selected
        If sel.InlineShapes.Count <> 1 Then Exit Function
        PageOfSelection = AreaPage(CStr(sel.InlineShapes(1).Title))
    ElseIf t = 2 Then
        ' A Word that may not change the document (read-only, Word for Mac without a licence) selects the
        ' picture like a character: a normal selection of the picture alone, or with the end of its paragraph.
        If sel.End - sel.Start < 1 Or sel.End - sel.Start > 2 Then Exit Function
        Set r = sel.Range
        If r.InlineShapes.Count <> 1 Then Exit Function
        PageOfSelection = AreaPage(CStr(r.InlineShapes(1).Title))
    End If
    Exit Function
Fail:
End Function

' The picture of page n (Nothing when the document has none).
Public Function DhPicture(ByVal n As Long) As Object
    Dim s As Object
    On Error Resume Next
    For Each s In ThisDocument.InlineShapes
        If AreaPage(CStr(s.Title)) = n Then
            Set DhPicture = s
            Exit Function
        End If
    Next s
End Function

' ---- base64 (plain VBA: what a Mac uses)

Private Sub DecInit()
    Dim i As Long
    For i = 0 To 255
        mDec(i) = -1
    Next i
    For i = 0 To 25
        mDec(65 + i) = i
        mDec(97 + i) = 26 + i
    Next i
    For i = 0 To 9
        mDec(48 + i) = 52 + i
    Next i
    mDec(43) = 62
    mDec(47) = 63
    mDecReady = True
End Sub

' Decodes the base64 text s into dest(); returns the number of bytes, -1 when the text is not base64.
Private Function B64Vba(ByVal s As String, ByRef dest() As Byte) As Long
    Dim src() As Byte, i As Long, a As Long, b As Long, c As Long, d As Long, pos As Long, n As Long
    On Error GoTo Fail
    If Not mDecReady Then DecInit
    n = Len(s)
    If n < 4 Or (n Mod 4) <> 0 Then
        If n = 0 Then
            B64Vba = 0
        Else
            B64Vba = -1
        End If
        Exit Function
    End If
    ReDim dest(0 To (n \ 4) * 3)
    src = s
    For i = 0 To UBound(src) - 7 Step 8
        a = mDec(src(i))
        b = mDec(src(i + 2))
        c = mDec(src(i + 4))
        d = mDec(src(i + 6))
        If a < 0 Or b < 0 Then GoTo Fail
        dest(pos) = (a * 4) Or (b \ 16)
        If c < 0 Then
            pos = pos + 1
        ElseIf d < 0 Then
            dest(pos + 1) = ((b And 15) * 16) Or (c \ 4)
            pos = pos + 2
        Else
            dest(pos + 1) = ((b And 15) * 16) Or (c \ 4)
            dest(pos + 2) = ((c And 3) * 64) Or d
            pos = pos + 3
        End If
    Next i
    B64Vba = pos
    Exit Function
Fail:
    B64Vba = -1
End Function

' Decodes base64 text; returns the number of bytes, -1 on failure. vbaOnly: the plain VBA way also on Windows.
Public Function DhB64(ByVal s As String, ByRef dest() As Byte, Optional ByVal vbaOnly As Boolean = False) As Long
#If Mac Then
    DhB64 = B64Vba(s, dest)
#Else
    Dim cb As Long
    On Error GoTo Fail
    If vbaOnly Then
        DhB64 = B64Vba(s, dest)
        Exit Function
    End If
    If Len(s) = 0 Then
        ReDim dest(0 To 0)
        Exit Function
    End If
    ' 1 = base64 without headers
    If CryptStringToBinaryW(StrPtr(s), Len(s), 1, 0, cb, 0, 0) = 0 Then GoTo Fail
    If cb < 1 Then GoTo Fail
    ReDim dest(0 To cb - 1)
    If CryptStringToBinaryW(StrPtr(s), Len(s), 1, VarPtr(dest(0)), cb, 0, 0) = 0 Then GoTo Fail
    DhB64 = cb
    Exit Function
Fail:
    DhB64 = B64Vba(s, dest)
#End If
End Function

' ---- files

' A relative path of a page file is used only when it stays inside the page's folder.
Private Function SafeRel(ByVal rel As String) As Boolean
    If Len(rel) = 0 Then Exit Function
    If InStr(1, rel, "..", vbBinaryCompare) > 0 Then Exit Function
    If InStr(1, rel, ":", vbBinaryCompare) > 0 Then Exit Function
    If InStr(1, rel, "\", vbBinaryCompare) > 0 Then Exit Function
    If Left$(rel, 1) = "/" Then Exit Function
    SafeRel = True
End Function

Private Function ParentOf(ByVal p As String) As String
    Dim k As Long
    k = InStrRev(p, Sep())
    If k > 1 Then ParentOf = Left$(p, k - 1)
End Function

' Writes n bytes with the file statements of VBA (this is what a Mac uses).
Public Function DhWriteBytesVba(ByVal path As String, ByRef b() As Byte, ByVal n As Long) As Boolean
    Dim f As Integer, opened As Boolean, part() As Byte, i As Long
    On Error GoTo Fail
    If Len(Dir$(path)) > 0 Then Kill path
    f = FreeFile
    Open path For Binary Access Write As #f
    opened = True
    If n > 0 Then
        If n = UBound(b) - LBound(b) + 1 Then
            Put #f, , b
        Else
            ' the array has room to spare: only the first n bytes are the file
            ReDim part(0 To n - 1)
            For i = 0 To n - 1
                part(i) = b(LBound(b) + i)
            Next i
            Put #f, , part
        End If
    End If
    Close #f
    DhWriteBytesVba = True
    Exit Function
Fail:
    On Error Resume Next
    If opened Then Close #f
End Function

Private Function VbaExists(ByVal p As String) As Boolean
    On Error Resume Next
    VbaExists = (Len(Dir$(p, vbDirectory)) > 0)
End Function

#If Mac Then

Public Function DhWriteBytes(ByVal path As String, ByRef b() As Byte, ByVal n As Long) As Boolean
    DhWriteBytes = DhWriteBytesVba(path, b, n)
End Function

Public Function DhFileExists(ByVal p As String) As Boolean
    DhFileExists = VbaExists(p)
End Function

Private Sub MakeDir(ByVal p As String)
    On Error Resume Next
    MkDir p
End Sub

Private Sub DeleteFile(ByVal p As String)
    On Error Resume Next
    Kill p
End Sub

Public Function DhEnv(ByVal key As String) As String
    DhEnv = Environ$(key)
End Function

#Else

' A path as the file functions of Windows take it. A long one (a file deep inside a page, below the folder of
' the user) is refused in its plain form, whatever the settings of the PC; with this prefix it is taken.
Private Function LongP(ByVal p As String) As String
    If Len(p) < 240 Or Left$(p, 4) = "\\?\" Then
        LongP = p
    ElseIf Left$(p, 2) = "\\" Then
        LongP = "\\?\UNC\" & Mid$(p, 3)
    ElseIf Mid$(p, 2, 2) = ":\" Then
        LongP = "\\?\" & p
    Else
        LongP = p
    End If
End Function

' A variable of the environment. Environ$ of VBA gives it in the code page of Windows: the folder of a user
' whose name has other letters comes back with "?" in their place, and nothing can be written there.
Public Function DhEnv(ByVal key As String) As String
    Dim buf As String, n As Long
    On Error Resume Next
    buf = String$(1024, vbNullChar)
    n = GetEnvironmentVariableW(StrPtr(key), StrPtr(buf), 1024)
    If n >= 1024 Then
        buf = String$(n + 1, vbNullChar)
        n = GetEnvironmentVariableW(StrPtr(key), StrPtr(buf), n + 1)
    End If
    If n > 0 And n < Len(buf) Then DhEnv = Left$(buf, n)
End Function

Private Sub DeleteFile(ByVal p As String)
    On Error Resume Next
    p = LongP(p)
    DeleteFileW StrPtr(p)
End Sub

Public Function DhWriteBytes(ByVal path As String, ByRef b() As Byte, ByVal n As Long) As Boolean
    Dim h As LongPtr, wr As Long
    On Error GoTo Fail
    path = LongP(path)
    ' write access, no sharing, always a new file, normal attributes
    h = CreateFileW(StrPtr(path), &H40000000, 0, 0, 2, &H80, 0)
    If h = 0 Or h = -1 Then Exit Function
    If n > 0 Then
        If WriteFile(h, VarPtr(b(LBound(b))), n, wr, 0) = 0 Then wr = -1
    End If
    CloseHandle h
    DhWriteBytes = (wr = n)
    Exit Function
Fail:
End Function

Public Function DhFileExists(ByVal p As String) As Boolean
    On Error Resume Next
    p = LongP(p)
    DhFileExists = (GetFileAttributesW(StrPtr(p)) <> -1)
End Function

Private Sub MakeDir(ByVal p As String)
    On Error Resume Next
    p = LongP(p)
    CreateDirectoryW StrPtr(p), 0
End Sub

#End If

' Makes the folder path with the missing folders above it. It looks upwards only as far as the first folder
' that exists: a Mac asks the person for permission when code looks at folders outside the area of Word.
Public Sub DhMakeDirs(ByVal path As String)
    Dim s As String, p As String, k As Long, todo() As String, n As Long, i As Long
    On Error Resume Next
    s = Sep()
    p = NoEndSep(path)
    If Len(p) = 0 Then Exit Sub
    Do While Not DhFileExists(p)
        n = n + 1
        ReDim Preserve todo(1 To n)
        todo(n) = p
        k = InStrRev(p, s)
        If k <= 1 Or n > 60 Then Exit Do
        p = Left$(p, k - 1)
    Loop
    For i = n To 1 Step -1
        MakeDir todo(i)
    Next i
End Sub

' True when a file can be written into the folder d (made when missing).
Private Function CanWrite(ByVal d As String) As Boolean
    Dim b(0 To 0) As Byte, p As String
    On Error GoTo Fail
    If Len(d) = 0 Then Exit Function
    DhMakeDirs d
    p = d & Sep() & "dochtml.probe"
    b(0) = 49
    If DhWriteBytes(p, b, 1) Then
        CanWrite = True
        DeleteFile p
    End If
    Exit Function
Fail:
End Function

Private Function NoEndSep(ByVal p As String) As String
    Do While Len(p) > 1 And Right$(p, 1) = Sep()
        p = Left$(p, Len(p) - 1)
    Loop
    NoEndSep = p
End Function

' The folder under which the files of the pages are written (found once).
Private Function CacheRoot() As String
    Dim p As String, k As Long, c(0 To 4) As String, i As Long
    If Len(mRoot) > 0 Then
        CacheRoot = mRoot
        Exit Function
    End If
    On Error Resume Next
    c(0) = NoEndSep(DhEnv("DOCHTML_CACHE"))
#If Mac Then
    ' 1. the temporary folder of Word (the browser may read it, Word may write it without asking)
    p = NoEndSep(Environ$("TMPDIR"))
    If Len(p) > 0 Then c(1) = p & "/doc-html"
    ' 2. the folder Office shares between its programs
    p = Application.StartupPath
    k = InStr(1, p, "UBF8T346G9.Office", vbTextCompare)
    If k > 0 Then c(2) = Left$(p, k + Len("UBF8T346G9.Office") - 1) & "/doc-html"
    ' 3. next to the document (Word asks for access to the folder once)
    p = ThisDocument.path
    If Len(p) > 0 And InStr(1, p, "://", vbBinaryCompare) = 0 Then c(3) = p & "/doc-html-files"
#Else
    p = DhEnv("LOCALAPPDATA")
    If Len(p) > 0 Then c(1) = p & "\doc-html\cache"
    p = NoEndSep(DhEnv("TEMP"))
    If Len(p) > 0 Then c(2) = p & "\doc-html"
#End If
    For i = 0 To 4
        If Len(c(i)) > 0 Then
            If CanWrite(c(i)) Then
                mRoot = c(i)
                Exit For
            End If
        End If
    Next i
    CacheRoot = mRoot
End Function

' Writes the files of page n into the folder d. Returns how many files were written, -1 when it failed.
' vbaIo: use the file statements and the base64 of VBA (always on a Mac; on Windows only for the self test).
Private Function ExtractTo(ByVal n As Long, ByVal d As String, ByVal vbaIo As Boolean) As Long
    Dim part As Object, files As Object, f As Object, bnode As Object
    Dim rel As String, nb As Long, got As Long, b() As Byte, p As String, ok As Boolean, cnt As Long, id As String
    On Error GoTo Fail
    Set part = DhPart()
    If part Is Nothing Then GoTo Fail
    Set files = part.SelectNodes("/*/file[@p='" & n & "']")
    DhMakeDirs d
    For Each f In files
        rel = DhAttr(f, "path")
        nb = CLng(Val(DhAttr(f, "bytes")))
        id = DhAttr(f, "blob")
        If Not SafeRel(rel) Then Err.Raise 5
        If nb > 0 Then
            Set bnode = part.SelectSingleNode("/*/blob[@id='" & id & "']")
            If bnode Is Nothing Then Err.Raise 5
            got = DhB64(bnode.Text, b, vbaIo)
            If got <> nb Then Err.Raise 5
        Else
            ReDim b(0 To 0)
        End If
        p = d & Sep() & Replace(rel, "/", Sep())
        DhMakeDirs ParentOf(p)
        If vbaIo Then
            ok = DhWriteBytesVba(p, b, nb)
        Else
            ok = DhWriteBytes(p, b, nb)
        End If
        If Not ok Then Err.Raise 75
        cnt = cnt + 1
    Next f
    ExtractTo = cnt
    Exit Function
Fail:
    LogIt "extract-fail page " & n & " " & rel & ": " & Err.Number & " " & Err.Description
    ExtractTo = -1
End Function

' The folder with the files of page n ("" when they could not be written). A folder that is complete is used
' again, also by the next Word session (its name is the fingerprint of the page's files).
Private Function EnsureFolder(ByVal n As Long) As String
    Dim root As String, d As String, mark(0 To 0) As Byte
    On Error GoTo Fail
    If n < 1 Or n > mCount Then Exit Function
    If Len(mFolder(n)) > 0 Then
        ' (the files may be gone again: a Mac clears its temporary folder file by file, also while Word runs)
        If DhFileExists(mFolder(n) & Sep() & Replace(mEntry(n), "/", Sep())) Then
            EnsureFolder = mFolder(n)
            Exit Function
        End If
        mFolder(n) = ""
    End If
    root = CacheRoot()
    If Len(root) = 0 Then
        LogIt "no folder to write the page files to"
        Exit Function
    End If
    d = root & Sep() & "dochtml_" & mHash(n)
    mark(0) = 49
    If DhFileExists(d & Sep() & DH_MARK) And DhFileExists(d & Sep() & Replace(mEntry(n), "/", Sep())) Then
        DhWriteBytes d & Sep() & DH_MARK, mark, 1
    Else
#If Mac Then
        If ExtractTo(n, d, True) < 1 Then Exit Function
#Else
        If ExtractTo(n, d, False) < 1 Then Exit Function
#End If
        If Not DhWriteBytes(d & Sep() & DH_MARK, mark, 1) Then Exit Function
        LogIt "files of page " & n & " -> " & d
    End If
    mFolder(n) = d
    EnsureFolder = d
    Exit Function
Fail:
    LogIt "folder-fail " & n & " " & Err.Number & " " & Err.Description
End Function

Private Function Since(ByVal t0 As Single) As Single
    Dim el As Single
    el = Timer - t0
    If el < 0 Then el = el + 86400!
    Since = el
End Function

' ---- the browser of the computer (the way of a Mac; the way of a Windows PC without the engine)

' Writes the values page n reads from the document into its folder (word-snapshot.js): a page that is opened in
' a browser has no Word to ask.
Private Sub WriteSnapshot(ByVal n As Long, ByVal d As String)
    Dim js As String, b() As Byte, i As Long, c As Long, k As Long, p As String, folder As String
    On Error GoTo Fail
    js = DlSnapshotJs(n)
    If Len(js) = 0 Then Exit Sub
    If js = mSnapSig(n) And mSnapOn(n) Then Exit Sub
    ' as UTF-8: the text is plain ASCII (DlSnapshotJs writes every other character as \uXXXX)
    ReDim b(0 To Len(js) - 1)
    For i = 1 To Len(js)
        c = AscW(Mid$(js, i, 1))
        If c < 0 Or c > 127 Then c = 63
        b(i - 1) = c
    Next i
    k = InStrRev(mEntry(n), "/")
    If k > 0 Then folder = Replace(Left$(mEntry(n), k), "/", Sep())
    p = d & Sep() & folder & "word-snapshot.js"
    If DhWriteBytes(p, b, Len(js)) Then
        mSnapSig(n) = js
        mSnapOn(n) = True
        mSnapAny = True
    End If
    Exit Sub
Fail:
    LogIt "snapshot-fail " & n & " " & Err.Number & " " & Err.Description
End Sub

' The pages that are open in a browser get the values of the document again (not more often than once a second).
Private Sub SnapRefresh(ByVal force As Boolean)
    Dim n As Long
    On Error Resume Next
    If Not mSnapAny Then Exit Sub
    If Not force Then
        If Since(mSnapAt) < 1 Then Exit Sub
    End If
    mSnapAt = Timer
    For n = 1 To mCount
        If mSnapOn(n) Then
            If Len(mFolder(n)) > 0 Then WriteSnapshot n, mFolder(n)
        End If
    Next n
End Sub

' Prepares page n for a browser - its files, and the values the document has now - and returns what to open
' ("" when that failed).
Public Function DocHtml_Export(ByVal n As Long) As String
    Dim d As String
    On Error Resume Next
    If Not LoadData() Then Exit Function
    If n < 1 Or n > mCount Then Exit Function
    If mKind(n) = "url" Then
        DocHtml_Export = mEntry(n)
        Exit Function
    End If
    d = EnsureFolder(n)
    If Len(d) = 0 Then Exit Function
    mSnapOn(n) = False
    WriteSnapshot n, d
    If mEvents Is Nothing Then
        Set mEvents = New clsDhEvents
        Set mEvents.App = Application
    End If
    DocHtml_Export = d & Sep() & Replace(mEntry(n), "/", Sep())
End Function

Private Sub OpenInBrowser(ByVal n As Long)
    Dim target As String
    On Error Resume Next
    If n < 1 Or n > mCount Then Exit Sub
    target = DocHtml_Export(n)
    If Len(target) = 0 Then
        MsgBox Msg(MSG_OPENFAIL_KO, MSG_OPENFAIL_EN) & vbLf & "(" & mLog & ")", vbExclamation, "doc-html"
        Exit Sub
    End If
    If DhEnv("DOCHTML_NOOPEN") = "1" Then
        ' the checks and the tests: no browser window on the person's screen
        LogIt "open (not opened) " & target
        Exit Sub
    End If
    If Not OsOpen(target, mKind(n) = "url") Then MsgBox Msg(MSG_OPENFAIL_KO, MSG_OPENFAIL_EN) & vbLf & vbLf & target, vbExclamation, "doc-html"
End Sub

' A check of what both systems share and a Mac depends on: the files of every page are written with the plain
' VBA way into a folder of their own and counted. Returns "ok <files>" or what failed.
Public Function DocHtml_SelfTest() As String
    Dim n As Long, d As String, root As String, cnt As Long, total As Long
    On Error GoTo Fail
    If Not LoadData() Then
        DocHtml_SelfTest = "no data"
        Exit Function
    End If
    root = CacheRoot()
    If Len(root) = 0 Then
        DocHtml_SelfTest = "no folder"
        Exit Function
    End If
    For n = 1 To mCount
        If mHas(n) And mKind(n) <> "url" Then
            d = root & Sep() & "selftest_" & mHash(n)
            cnt = ExtractTo(n, d, True)
            If cnt < 1 Then
                DocHtml_SelfTest = "page " & n & " failed: " & mLog
                Exit Function
            End If
            If Not DhFileExists(d & Sep() & Replace(mEntry(n), "/", Sep())) Then
                DocHtml_SelfTest = "page " & n & ": the page file is not there"
                Exit Function
            End If
            total = total + cnt
        End If
    Next n
    DocHtml_SelfTest = "ok " & total & " " & root
    Exit Function
Fail:
    DocHtml_SelfTest = "error " & Err.Number & " " & Err.Description
End Function

' The page whose picture a double click hit. Word tells of the double click before it selects anything: the
' picture is selected already (the first click did it), or - in a Word that may not change the document and so
' selects no pictures (read-only, Word for Mac without a licence) - the insertion point sits right next to it.
Private Function PageAtClick() As Long
    Dim sel As Object, r As Object, a As Long, b As Long, last As Long
    On Error GoTo Fail
    PageAtClick = PageOfSelection()
    If PageAtClick > 0 Then Exit Function
    If Not Application.ActiveDocument Is ThisDocument Then Exit Function
    Set sel = Application.Selection
    ' 1 = an insertion point, in the main text
    If sel.Type <> 1 Then Exit Function
    If sel.StoryType <> 1 Then Exit Function
    a = sel.Start - 1
    If a < 0 Then a = 0
    b = sel.Start + 1
    last = ThisDocument.Content.End
    If b > last Then b = last
    If b <= a Then Exit Function
    Set r = ThisDocument.Range(a, b)
    If r.InlineShapes.Count <> 1 Then Exit Function
    PageAtClick = AreaPage(CStr(r.InlineShapes(1).Title))
    Exit Function
Fail:
    PageAtClick = 0
End Function

' Whether Word tells this code what happens in the document, and what is selected now.
Private Function EventsText() As String
    Dim s As String
    On Error Resume Next
    s = "events " & IIf(mEvents Is Nothing, "off", "on") & ": started " & mEvN(0) & ", selection " & mEvN(1) & ", double click " & mEvN(2) & ", other " & mEvN(3)
    s = s & "; selected: kind " & Application.Selection.Type & ", " & (Application.Selection.End - Application.Selection.Start) & " long, page " & PageOfSelection()
#If Mac Then
    s = s & "; a document last started the code by itself: " & StartNoteText()
#End If
    EventsText = s
End Function

' What a person runs when a page does not come up (Alt+F8 on Windows, Tools > Macro > Macros on a Mac): what
' this document holds, and whether the files of its pages can be written on this computer. The same text is
' kept as the file dochtml-check.txt in the folder of the pages.
Public Sub DocHtml_Check()
    Dim s As String, f As Integer, p As String, ev As String
    On Error Resume Next
    ev = EventsText()
    Hook
    s = "self test: " & DocHtml_SelfTest() & vbLf & ev & vbLf & DocHtml_Status()
    If Len(s) > 1500 Then s = Left$(s, 1500)
    p = CacheRoot()
    If Len(p) > 0 Then
        f = FreeFile
        Open p & Sep() & "dochtml-check.txt" For Output As #f
        Print #f, s
        Close #f
    End If
    If DhEnv("DOCHTML_NOOPEN") <> "1" Then MsgBox s, vbInformation, "doc-html " & DH_VERSION
End Sub

#If Mac Then

' Runs a command line in the shell of the Mac; returns its exit status (0 = fine), -1 when it could not run.
Private Function MacShell(ByVal cmd As String) As Long
    Dim f As LongPtr
    On Error GoTo Fail
    f = dh_popen(cmd, "r")
    If f = 0 Then
        MacShell = -1
        Exit Function
    End If
    MacShell = dh_pclose(f)
    Exit Function
Fail:
    MacShell = -1
End Function

Private Function ShQuote(ByVal s As String) As String
    ShQuote = "'" & Replace(s, "'", "'\''") & "'"
End Function

Private Function OsOpen(ByVal target As String, ByVal isUrl As Boolean) As Boolean
    Dim link As String
    ' 1. "open" hands the file to the browser the person has chosen
    If MacShell("/usr/bin/open " & ShQuote(target)) = 0 Then
        OsOpen = True
        Exit Function
    End If
    ' 2. Word's own way
    On Error Resume Next
    If isUrl Then
        link = target
    Else
        link = "file://" & Replace(target, " ", "%20")
    End If
    Err.Clear
    ThisDocument.FollowHyperlink link
    OsOpen = (Err.Number = 0)
    If Not OsOpen Then LogIt "open-fail " & Err.Number & " " & Err.Description
End Function

' When the document last started this code by itself, kept as a small file in the folder of the pages:
' DocHtml_Check tells it, also when Word has forgotten in between what this code knew.
Private Sub StartNote()
    Dim f As Integer, p As String
    On Error Resume Next
    p = CacheRoot()
    If Len(p) = 0 Then Exit Sub
    f = FreeFile
    Open p & Sep() & "dochtml-start.txt" For Output As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Close #f
End Sub

Private Function StartNoteText() As String
    Dim f As Integer, p As String, s As String
    On Error GoTo Fail
    StartNoteText = "never"
    p = CacheRoot()
    If Len(p) = 0 Then Exit Function
    p = p & Sep() & "dochtml-start.txt"
    If Not VbaExists(p) Then Exit Function
    f = FreeFile
    Open p For Input As #f
    Line Input #f, s
    Close #f
    StartNoteText = s
    Exit Function
Fail:
    On Error Resume Next
    Close #f
End Function

Public Function DocHtml_Status() As String
    On Error Resume Next
    LoadData
    DocHtml_Status = "doc-html " & DH_VERSION & " (Mac) pages=" & mCount & " folder=" & CacheRoot() & vbLf & mLog
End Function

' Tells the person what a double click on the picture does (the status bar; the selection is a page's picture).
Public Sub DhHint()
    On Error Resume Next
    If Not LoadData() Then Exit Sub
    If PageOfSelection() > 0 Then Application.StatusBar = Msg(MSG_HINT_KO, MSG_HINT_EN)
End Sub

#Else

Private Function OsOpen(ByVal target As String, ByVal isUrl As Boolean) As Boolean
    On Error Resume Next
    OsOpen = (ShellExecuteW(0, StrPtr("open"), StrPtr(target), 0, 0, 1) > 32)
End Function

Public Sub DhHint()
End Sub

' =========================================================================== Windows: the page in the document

' Removes page folders that no document has used for a month.
Private Sub CleanCache()
    Dim fso As Object, f As Object, root As String, t As Date, old As Boolean
    On Error Resume Next
    root = CacheRoot()
    If Len(root) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then Exit Sub
    If Not fso.FolderExists(root) Then Exit Sub
    For Each f In fso.GetFolder(root).SubFolders
        If Left$(f.Name, 8) = "dochtml_" Or Left$(f.Name, 9) = "selftest_" Then
            old = False
            If fso.FileExists(f.path & "\" & DH_MARK) Then
                t = fso.GetFile(f.path & "\" & DH_MARK).DateLastModified
                old = (Now - t > 30)
            Else
                old = (Now - f.DateLastModified > 1)
            End If
            If old Then fso.DeleteFolder f.path, True
        End If
    Next f
    ' drawings of pages (for the still pictures) that are older than a day
    For Each f In fso.GetFolder(root).Files
        If Left$(f.Name, 6) = "dhpic_" Then
            If Now - f.DateLastModified > 1 Then fso.DeleteFile f.path, True
        End If
    Next f
End Sub

' ---- time, and how long the work takes

' Milliseconds since this code first asked (a fine clock; Timer of VBA moves in steps of 1/64 second).
Public Function DhNowMs() As Double
    Dim c As Currency
    If mPfFreq = 0 Then
        QueryPerformanceFrequency mPfFreq
        QueryPerformanceCounter mPfT0
    End If
    If mPfFreq = 0 Then
        DhNowMs = CDbl(Timer) * 1000#
        Exit Function
    End If
    QueryPerformanceCounter c
    DhNowMs = CDbl(c - mPfT0) / CDbl(mPfFreq) * 1000#
End Function

Public Sub DhPerfAdd(ByVal what As Long, ByVal t0 As Double)
    Dim ms As Double
    ms = DhNowMs() - t0
    If ms < 0 Then Exit Sub
    mPfN(what) = mPfN(what) + 1
    mPfSum(what) = mPfSum(what) + ms
    If ms > mPfMax(what) Then mPfMax(what) = ms
End Sub

' How long the work of this code takes, in milliseconds: a quick beat of the timer, a full look at the window,
' a look at the document for the pages, a write of a page. anew: start counting again.
Public Function DocHtml_Perf(Optional ByVal anew As Boolean = False) As String
    Dim i As Long, s As String, avg As Double, nm As Variant
    On Error Resume Next
    nm = Array("tick", "look", "feed", "write")
    For i = 0 To 3
        avg = 0
        If mPfN(i) > 0 Then avg = mPfSum(i) / mPfN(i)
        s = s & nm(i) & " n=" & mPfN(i) & " avg=" & Trim$(Str$(Round(avg, 4))) & " max=" & Trim$(Str$(Round(mPfMax(i), 3))) & "; "
        If anew Then
            mPfN(i) = 0
            mPfSum(i) = 0
            mPfMax(i) = 0
        End If
    Next i
    DocHtml_Perf = s & "ticks=" & mTicks & " every=" & mTickMs & "ms"
End Function

' The window of this document the pages are shown in (Nothing when there is none to show them in).
Private Function OwnWindow() As Object
    Dim w As Object
    On Error GoTo Fail
    Set w = ThisDocument.ActiveWindow
    If w Is Nothing Then Exit Function
    If Not w.Visible Then Exit Function
    ' 2 = minimized
    If w.WindowState = 2 Then Exit Function
    Set OwnWindow = w
    Exit Function
Fail:
End Function

' The windows the text of the document is drawn in (class _WwG), below the window hTop of the document.
Private Sub FindPanes(ByVal hTop As LongPtr)
    Dim hF As LongPtr, hB As LongPtr, hG As LongPtr, guard As Long
    On Error Resume Next
    mPaneN = 0
    hF = FindWindowExW(hTop, 0, StrPtr("_WwF"), 0)
    If hF = 0 Then Exit Sub
    hB = FindWindowExW(hF, 0, StrPtr("_WwB"), 0)
    Do While hB <> 0 And guard < 8
        guard = guard + 1
        hG = FindWindowExW(hB, 0, StrPtr("_WwG"), 0)
        Do While hG <> 0 And mPaneN < 4
            If IsWindowVisible(hG) <> 0 Then
                mPaneN = mPaneN + 1
                mPane(mPaneN) = hG
            End If
            hG = FindWindowExW(hB, hG, StrPtr("_WwG"), 0)
        Loop
        hB = FindWindowExW(hF, hB, StrPtr("_WwB"), 0)
    Loop
End Sub

' The text window that shows most of the rectangle (screen pixels); 0 when none shows any of it.
Private Function PaneFor(ByVal l As Long, ByVal t As Long, ByVal w As Long, ByVal h As Long) As LongPtr
    Dim i As Long, rc As RECT_T, ow As Long, oh As Long, best As Double, a As Double
    On Error Resume Next
    For i = 1 To mPaneN
        GetWindowRect mPane(i), rc
        ow = IIf(l + w < rc.Right, l + w, rc.Right) - IIf(l > rc.Left, l, rc.Left)
        oh = IIf(t + h < rc.Bottom, t + h, rc.Bottom) - IIf(t > rc.Top, t, rc.Top)
        If ow > 0 And oh > 0 Then
            a = CDbl(ow) * CDbl(oh)
            If a > best Then
                best = a
                PaneFor = mPane(i)
            End If
        End If
    Next i
End Function

' Looks for the pictures of the pages in the text. Returns how many pages have one.
Private Function ScanAreas() As Long
    Dim s As Object, n As Long, cnt As Long, seen() As Boolean, was As Long
    On Error Resume Next
    mScanAt = Timer
    mCheckAt = mScanAt
    mScanned = True
    was = mAreaN
    ReDim seen(1 To mCount)
    For Each s In ThisDocument.InlineShapes
        n = AreaPage(CStr(s.Title))
        If n > 0 Then
            If Not seen(n) Then
                seen(n) = True
                cnt = cnt + 1
                If mUp Then
                    Set mIls(n) = s
                    Set mRng(n) = s.Range
                    mPtW(n) = s.Width
                    mPtH(n) = s.Height
                    ' 1 = the main text of the document
                    mMain(n) = (mRng(n).StoryType = 1)
                    mMissA(n) = 0
                End If
            End If
        End If
    Next s
    If mUp Then
        For n = 1 To mCount
            If Not seen(n) Then
                Set mIls(n) = Nothing
                Set mRng(n) = Nothing
            End If
        Next n
    End If
    mAreaN = cnt
    ScanAreas = cnt
    ' A picture that is not there (the person removed it) is looked for again, in case it comes back (undo):
    ' after 2.5 seconds, then after longer and longer, never more often than every 20 seconds in the end. A
    ' document can have hundreds of pictures, and reading them all takes Word a moment.
    If cnt >= PagesWanted() Or cnt <> was Or mScanGap < 2.5 Then
        mScanGap = 2.5
    ElseIf mScanGap < 20 Then
        mScanGap = mScanGap * 2
        If mScanGap > 20 Then mScanGap = 20
    End If
End Function

Private Function PagesWanted() As Long
    Dim n As Long
    For n = 1 To mCount
        If mHas(n) Then PagesWanted = PagesWanted + 1
    Next n
End Function

' Is every picture the last scan found still there, with its title? (One question to Word for each page, in
' place of reading every picture of the document.) Its size on paper is read along.
Private Function AreasValid() As Boolean
    Dim n As Long
    On Error GoTo Fail
    For n = 1 To mCount
        If Not mIls(n) Is Nothing Then
            If AreaPage(CStr(mIls(n).Title)) <> n Then Exit Function
            mPtW(n) = mIls(n).Width
            mPtH(n) = mIls(n).Height
        End If
    Next n
    AreasValid = True
    Exit Function
Fail:
End Function

' Must the pictures of the document be read again?
Private Function NeedScan(ByVal isTick As Boolean) As Boolean
    If Not mScanned Then
        NeedScan = True
        Exit Function
    End If
    ' events can come many in a second (every move of the cursor is one): a look at most every 0.3 seconds
    If Since(mCheckAt) < IIf(isTick, 2.5, 0.3) Then Exit Function
    mCheckAt = Timer
    If Not AreasValid() Then
        NeedScan = True
    ElseIf mAreaN < PagesWanted() Then
        NeedScan = (Since(mScanAt) >= mScanGap)
    End If
End Function

' Container of a view: a child of the text window, made in that window's DPI context. It clips the view
' (a page that is partly scrolled out of sight shows only its visible part).
Private Function MakeBox(ByVal hHost As LongPtr) As LongPtr
    Dim oldCtx As LongPtr, gotCtx As Boolean
    On Error Resume Next
    oldCtx = SetThreadDpiAwarenessContext(GetWindowDpiAwarenessContext(hHost))
    gotCtx = (Err.Number = 0 And oldCtx <> 0)
    Err.Clear
    ' child window that clips its children and siblings; an owner-drawn static paints nothing itself
    MakeBox = CreateWindowExW(0, StrPtr("Static"), StrPtr(DH_TOKEN), &H40000000 Or &H2000000 Or &H4000000 Or &HD&, 0, 0, 16, 16, hHost, 0, 0, 0)
    If gotCtx Then SetThreadDpiAwarenessContext oldCtx
    Err.Clear
End Function

' Containers in a text window that no longer belong to running code (the project was reset) are removed.
Private Sub SweepBoxes(ByVal hHost As LongPtr)
    Dim h As LongPtr, nxt As LongPtr, i As Long, mine As Boolean, guard As Long
    On Error Resume Next
    h = FindWindowExW(hHost, 0, StrPtr("Static"), StrPtr(DH_TOKEN))
    Do While h <> 0 And guard < 600
        guard = guard + 1
        nxt = FindWindowExW(hHost, h, StrPtr("Static"), StrPtr(DH_TOKEN))
        mine = False
        If mUp Then
            For i = 1 To mCount
                If mBox(i) = h Then mine = True
            Next i
        End If
        If Not mine Then DestroyWindow h
        h = nxt
    Loop
End Sub

Private Sub SetupArrays()
    ReDim mBox(1 To mCount)
    ReDim mBoxHost(1 To mCount)
    ReDim mState(1 To mCount)
    ReDim mShown(1 To mCount)
    ReDim mWarm(1 To mCount)
    ReDim mWarmAt(1 To mCount)
    ReDim mSince(1 To mCount)
    ReDim mFx(1 To mCount)
    ReDim mFy(1 To mCount)
    ReDim mFw(1 To mCount)
    ReDim mFh(1 To mCount)
    ReDim mVx(1 To mCount)
    ReDim mVy(1 To mCount)
    ReDim mVw(1 To mCount)
    ReDim mVh(1 To mCount)
    ReDim mZoomF(1 To mCount)
    ReDim mErr(1 To mCount)
    ReDim mIls(1 To mCount)
    ReDim mRng(1 To mCount)
    ReDim mPtW(1 To mCount)
    ReDim mPtH(1 To mCount)
    ReDim mOn(1 To mCount)
    ReDim mSx(1 To mCount)
    ReDim mSy(1 To mCount)
    ReDim mSw(1 To mCount)
    ReDim mSh(1 To mCount)
    ReDim mMain(1 To mCount)
    ReDim mMissA(1 To mCount)
    ReDim mMissB(1 To mCount)
    ReDim mCx(1 To mCount)
    ReDim mCy(1 To mCount)
    ReDim mPicSig(1 To mCount)
End Sub

' The arrays of the views exist (the engine itself starts when the first page comes into sight).
Private Sub HostUp()
    If mUp Then Exit Sub
    SetupArrays
    mTop = 0
    mScanned = False
    mUp = True
End Sub

Private Function EngineUp() As Boolean
    If mEngineBad Then Exit Function
    If WvReady() Then
        EngineUp = True
        Exit Function
    End If
    If Not WvStart() Then
        mEngineBad = True
        LogIt "engine-off: " & WvWhy
        Exit Function
    End If
    WvSetup mCount
    LogIt "engine up"
    EngineUp = True
End Function

' Timer callback: keeps the views on their pictures.
Private Sub DhTickProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    On Error Resume Next
    If mTick = 0 Or idEvent <> mTick Then
        ' a timer of code that is gone (the project was reset)
        KillTimer 0, idEvent
        Exit Sub
    End If
    If mBusy Then Exit Sub
    mTicks = mTicks + 1
    DhSync "tick"
End Sub

' How long ago the person last moved the mouse or pressed a key (anywhere), in milliseconds.
Public Function DhInputAgo() As Double
    Dim li As LASTINPUT_T, d As Double
    On Error Resume Next
    If mFakeOn Then
        DhInputAgo = mFakeAgo
        Exit Function
    End If
    DhInputAgo = 100000#
    li.cbSize = 8
    If GetLastInputInfo(li) = 0 Then Exit Function
    d = CDbl(GetTickCount()) - CDbl(li.dwTime)
    If d < 0 Then d = d + 4294967296#
    DhInputAgo = d
End Function

' calm: no page is on the screen and none is loading (the beat only has to notice that one comes into sight)
Private Sub StartTick(Optional ByVal calm As Boolean = False)
    Dim ms As Long, fg As LongPtr
    On Error Resume Next
    If mResume Then Exit Sub
    ' as quick as the screen while something moves (the view follows the text) and while the person is doing
    ' something with mouse or keys (a scroll that begins is followed at once), calm while nothing happens, and
    ' slow while the person works in another program
    ms = 50
    If mMoved Then
        If Since(mMovedAt) < 0.8 Then
            ms = 10
        Else
            mMoved = False
        End If
    End If
    If ms > 10 Then
        fg = GetForegroundWindow()
        If fg <> 0 And mTop <> 0 And fg <> mTop Then
            ms = 200
        ElseIf DhInputAgo() < 1500# Then
            ms = 16
            If calm Then ms = 33
        ElseIf calm Then
            ms = 100
        End If
    End If
    If mTick <> 0 And ms = mTickMs Then Exit Sub
    If mTick <> 0 Then KillTimer 0, mTick
    mTickMs = ms
    mTick = SetTimer(0, 0, ms, AddressOf DhTickProc)
End Sub

Private Sub StopTick()
    On Error Resume Next
    If mTick <> 0 Then KillTimer 0, mTick
    mTick = 0
    mTickMs = 0
End Sub

Private Sub HidePage(ByVal n As Long)
    On Error Resume Next
    If Not mUp Then Exit Sub
    If n < 1 Or n > mCount Then Exit Sub
    If mShown(n) Or mWarm(n) Then
        If mBox(n) <> 0 Then ShowWindow mBox(n), 0
        WvVisible n, False
        If mShown(n) Then WvPost n, "vis" & ChrW$(31) & "0"
        mShown(n) = False
        mWarm(n) = False
    End If
End Sub

Private Sub HideAll()
    Dim i As Long
    On Error Resume Next
    If Not mUp Then Exit Sub
    For i = 1 To mCount
        HidePage i
        mOn(i) = False
    Next i
    mFastOk = False
End Sub

' The views and their containers go (the window of the document changed); the engine stays.
Private Sub DropBoxes()
    Dim i As Long
    On Error Resume Next
    If Not mUp Then Exit Sub
    For i = 1 To mCount
        WvDrop i
        If mBox(i) <> 0 Then
            If IsWindow(mBox(i)) <> 0 Then DestroyWindow mBox(i)
        End If
        mBox(i) = 0
        mBoxHost(i) = 0
        mState(i) = 0
        mShown(i) = False
        mWarm(i) = False
        mZoomF(i) = 0
        mOn(i) = False
        DlDrop i
    Next i
    mFastOk = False
End Sub

' Everything of the engine goes. The next DhSync starts it again.
Private Sub DhDown()
    On Error Resume Next
    StopTick
    If mUp Then
        DropBoxes
        WvStop
        mUp = False
        LogIt "engine down"
    End If
    mTop = 0
    mAreaN = 0
    mScanned = False
    mStopAsked = False
    Set mFastWin = Nothing
End Sub

Private Function UrlPath(ByVal rel As String) As String
    Dim i As Long, c As Long, r As String, ch As String
    For i = 1 To Len(rel)
        ch = Mid$(rel, i, 1)
        c = AscW(ch)
        If c < 0 Then c = c + 65536
        If (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Or ch = "-" Or ch = "." Or ch = "_" Or ch = "~" Or ch = "/" Then
            r = r & ch
        ElseIf c < &H80 Then
            r = r & "%" & Right$("0" & Hex$(c), 2)
        ElseIf c < &H800 Then
            r = r & "%" & Hex$(&HC0 Or (c \ 64)) & "%" & Hex$(&H80 Or (c And 63))
        Else
            r = r & "%" & Hex$(&HE0 Or (c \ 4096)) & "%" & Hex$(&H80 Or ((c \ 64) And 63)) & "%" & Hex$(&H80 Or (c And 63))
        End If
    Next i
    UrlPath = r
End Function

' file:///... address of a path (used when the folder cannot be served under its own host name).
Private Function FileUrl(ByVal p As String) As String
    Dim buf As String, n As Long
    On Error Resume Next
    buf = String$(4200, vbNullChar)
    n = 4190
    If UrlCreateFromPathW(StrPtr(p), StrPtr(buf), n, 0) = 0 And n > 0 Then
        FileUrl = Left$(buf, n)
    Else
        FileUrl = "file:///" & Replace(p, "\", "/")
    End If
End Function

Private Function HostName(ByVal n As Long) As String
    HostName = "p" & n & "-" & LCase$(mDocId) & DH_HOST_TLD
End Function

' The script that gives a page its "word" object (the build tool keeps it in the data part).
Private Function BridgeJs() As String
    Dim part As Object, node As Object, b() As Byte, n As Long
    On Error GoTo Fail
    If mBridgeRead Then
        BridgeJs = mBridgeJs
        Exit Function
    End If
    mBridgeRead = True
    Set part = DhPart()
    If part Is Nothing Then Exit Function
    Set node = part.SelectSingleNode("/*/asset[@name='bridge']")
    If node Is Nothing Then Exit Function
    n = DhB64(node.Text, b)
    If n < 1 Then Exit Function
    ' the script is plain ASCII (the build tool sees to it)
    ReDim Preserve b(0 To n - 1)
    mBridgeJs = StrConv(b, vbUnicode)
    BridgeJs = mBridgeJs
    Exit Function
Fail:
End Function

' Makes the view of page n and begins to load the page (the view stays invisible until the page has loaded).
Private Sub StartPage(ByVal n As Long)
    Dim d As String, url As String
    On Error GoTo Fail
    mState(n) = -1
    If Not EngineUp() Then Exit Sub
    If mKind(n) <> "url" Then
        d = EnsureFolder(n)
        If Len(d) = 0 Then
            LogIt "no-files " & n
            Exit Sub
        End If
    End If
    ' The view takes a moment to come (seconds on a slow PC), and Word answers others meanwhile. Until the
    ' view has come or has not, the page is one that loads, not one that failed.
    mState(n) = 1
    If Not WvCreate(n, mBox(n), mBg(n)) Then
        mState(n) = -1
        LogIt "view-fail " & n & " " & WvWhy
        Exit Sub
    End If
    mState(n) = -1
    If mStopAsked Then Exit Sub
    WvInject n, READY_JS1 & READY_JS2 & READY_JS3
    DlDrop n
    If mKind(n) = "url" Then
        ' a page from the web: it may go where it likes, and it gets nothing of the document
        url = mEntry(n)
        WvLock n, ""
    Else
        If WvMapFolder(n, HostName(n), d) Then
            ' the folder is served under a name of its own: a secure address, as on a web server
            url = "https://" & HostName(n) & "/" & UrlPath(mEntry(n))
            WvLock n, "https://" & HostName(n) & "/"
        Else
            url = FileUrl(d & "\" & Replace(mEntry(n), "/", "\"))
            WvLock n, "file://"
        End If
        ' the page's own files get the "word" object: this document
        WvInject n, DlStartJs(n)
        If Len(BridgeJs()) > 0 Then WvInject n, BridgeJs()
    End If
    mErr(n) = ""
    mZoomF(n) = 0
    mState(n) = 1
    mSince(n) = Timer
    WvGo n, url
    LogIt "go " & n & " " & url
    Exit Sub
Fail:
    LogIt "start-fail " & n & " " & Err.Number & " " & Err.Description
End Sub

' Zoom of the view. A page with a canvas ("canvas") always gets a window of exactly that many CSS px, whatever
' the zoom of the document and the scaling of the screen: it is drawn like a figure. A page without one
' ("fluid") gets as many CSS px as its picture is wide on paper, and is laid out anew when that changes.
Private Sub FitZoom(ByVal n As Long, ByVal w As Long)
    Dim dpi As Long, dip As Double, z As Double, css As Double
    On Error Resume Next
    dpi = GetDpiForWindow(mBox(n))
    If Err.Number <> 0 Or dpi < 48 Then dpi = 96
    Err.Clear
    dip = CDbl(w) * 96# / dpi
    If mMode(n) = "fluid" And mPtW(n) > 8 Then
        css = CDbl(mPtW(n)) * 96# / 72#
    Else
        css = mCw(n)
    End If
    z = dip / css
    If z < 0.05 Then z = 0.05
    If Abs(z - mZoomF(n)) > 0.0004 Then
        mZoomF(n) = z
        WvZoom n, z
    End If
End Sub

' Puts page n over its picture (x, y, w, h in pixels of the text window hHost; clip = what that window shows).
' True when something moved.
' Is the container of page n still where this code put it? Word moves the windows in its text along when it
' moves the text itself (after a change of the zoom, for one): the place this code remembers is then not the
' place the container has.
Private Function BoxInPlace(ByVal n As Long) As Boolean
    Dim rc As RECT_T, p As POINT_T
    On Error GoTo Fail
    If mBox(n) = 0 Or mBoxHost(n) = 0 Then Exit Function
    GetWindowRect mBox(n), rc
    p.x = rc.Left
    p.y = rc.Top
    ScreenToClient mBoxHost(n), p
    BoxInPlace = (p.x = mVx(n) And p.y = mVy(n) And (rc.Right - rc.Left) = mVw(n) And (rc.Bottom - rc.Top) = mVh(n))
    Exit Function
Fail:
End Function

Private Function PlacePage(ByVal n As Long, ByVal hHost As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByRef clip As RECT_T) As Boolean
    Dim vx As Long, vy As Long, vr As Long, vb As Long, vw As Long, vh As Long
    Dim boxMoved As Boolean, inner As Boolean
    vx = x
    If clip.Left > vx Then vx = clip.Left
    vy = y
    If clip.Top > vy Then vy = clip.Top
    vr = x + w
    If clip.Right < vr Then vr = clip.Right
    vb = y + h
    If clip.Bottom < vb Then vb = clip.Bottom
    vw = vr - vx
    vh = vb - vy
    If vw < 8 Or vh < 8 Or w < 24 Or h < 24 Then
        HidePage n
        Exit Function
    End If
    If mState(n) < 0 Then Exit Function
    If mBox(n) <> 0 Then
        If IsWindow(mBox(n)) = 0 Then
            ' the container went with its parent window: the view is gone too
            WvDrop n
            DlDrop n
            mBox(n) = 0
            mState(n) = 0
            mShown(n) = False
            mWarm(n) = False
        End If
    End If
    If mBox(n) = 0 Then
        mBox(n) = MakeBox(hHost)
        If mBox(n) = 0 Then
            mState(n) = -1
            LogIt "no-box " & n
            Exit Function
        End If
        mBoxHost(n) = hHost
        mVw(n) = -1
        mFw(n) = -1
    ElseIf mBoxHost(n) <> hHost Then
        ' the picture is now in the other half of a split window: the view moves over with its page as it is
        SetParent mBox(n), hHost
        mBoxHost(n) = hHost
        mVw(n) = -1
        mFw(n) = -1
    End If
    If mVw(n) >= 0 Then
        If Not BoxInPlace(n) Then mVw(n) = -1
    End If
    boxMoved = (vx <> mVx(n) Or vy <> mVy(n) Or vw <> mVw(n) Or vh <> mVh(n))
    inner = ((x - vx) <> (mFx(n) - mVx(n))) Or ((y - vy) <> (mFy(n) - mVy(n))) Or (w <> mFw(n)) Or (h <> mFh(n))
    ' 4 = keep the z order, 16 = do not activate
    If boxMoved Then SetWindowPos mBox(n), 0, vx, vy, vw, vh, &H4& Or &H10&
    mVx(n) = vx
    mVy(n) = vy
    mVw(n) = vw
    mVh(n) = vh
    mFx(n) = x
    mFy(n) = y
    mFw(n) = w
    mFh(n) = h
    If mState(n) = 0 Then
        StartPage n
        If mStopAsked Then Exit Function
        If mState(n) <> 1 Then Exit Function
        inner = True
    End If
    If inner Then WvBounds n, x - vx, y - vy, w, h
    FitZoom n, w
    If boxMoved Or inner Then WvMoved n
    If Not mShown(n) Then
        If mState(n) = 2 Or Since(mSince(n)) > 4 Then
            If Not mWarm(n) Then
                ' first the view draws itself while its container is still hidden; a moment later the
                ' container appears with the finished picture (no flash of an empty box)
                WvVisible n, True
                mWarm(n) = True
                mWarmAt(n) = Timer
            ElseIf Since(mWarmAt(n)) >= 0.12 Then
                ' 8 = show without activating
                ShowWindow mBox(n), 8
                mShown(n) = True
                mWarm(n) = False
                WvPost n, "vis" & ChrW$(31) & "1"
                LogIt "show " & n & " @" & vx & "," & vy & " " & vw & "x" & vh & " of " & w & "x" & h & " zoom " & Format$(mZoomF(n), "0.000")
            End If
            PlacePage = True
        End If
    End If
    If boxMoved Or inner Then PlacePage = True
End Function

' Where the picture of page n is on the screen (pixels). False when it is not on the screen at all.
Private Function AreaRect(ByVal win As Object, ByVal n As Long, ByRef l As Long, ByRef t As Long, ByRef w As Long, ByRef h As Long) As Boolean
    On Error GoTo Fail
    If mRng(n) Is Nothing Then Exit Function
    win.GetPoint l, t, w, h, mRng(n)
    AreaRect = (w > 0 And h > 0)
    Exit Function
Fail:
End Function

' Word answers the question "where is this picture" also for a picture many pages away from what the window
' shows - with a place ON the screen that is not true (seen in Word 2024: the place the picture would have if
' its own page were shown), and it takes Word 10 to 20 ms to make that answer up. So the answer is asked for
' only when the picture is near the text the window shows, and it is believed only when the text at that place
' of the screen really is the picture.

' Which character of the main text is at this point of the screen (or nearest to it); -1 when Word cannot tell.
Private Function TextAt(ByVal win As Object, ByVal x As Long, ByVal y As Long) As Long
    Dim o As Object
    On Error GoTo Fail
    TextAt = -1
    Set o = win.RangeFromPoint(x, y)
    If o Is Nothing Then Exit Function
    If TypeName(o) = "Range" Then
        If o.StoryType = 1 Then TextAt = o.Start
    Else
        ' a picture in the text
        If o.Range.StoryType = 1 Then TextAt = o.Range.Start
    End If
    Exit Function
Fail:
    TextAt = -1
End Function

' The text the window shows: from the character at its top left corner to the one at its bottom right corner
' (with two halves of a split window: of both).
Private Function ShownSpan(ByVal win As Object, ByRef a As Long, ByRef b As Long, Optional ByRef first As Long) As Boolean
    Dim i As Long, rc As RECT_T, p As Long, q As Long
    On Error GoTo Fail
    a = -1
    b = -1
    first = -1
    For i = 1 To mPaneN
        GetWindowRect mPane(i), rc
        p = TextAt(win, rc.Left + 3, rc.Top + 3)
        q = TextAt(win, rc.Right - 3, rc.Bottom - 3)
        If p < 0 Or q < 0 Then Exit Function
        If i = 1 Then first = p
        If q < p Then
            p = p Xor q
            q = p Xor q
            p = p Xor q
        End If
        If a < 0 Or p < a Then a = p
        If q > b Then b = q
    Next i
    ShownSpan = (a >= 0)
    Exit Function
Fail:
End Function

' Where the picture of page n is in the text, seen from what the window shows: 2 = in it (or it cannot be
' told: then Word is asked for its place), 1 = just before or after it (it may reach into the window), 0 = far
' away (not asked).
Private Function NearShown(ByVal n As Long, ByVal spanOk As Boolean, ByVal a As Long, ByVal b As Long) As Long
    Dim p As Long
    On Error GoTo Fail
    NearShown = 2
    If Not spanOk Then Exit Function
    If Not mMain(n) Then Exit Function
    p = mRng(n).Start
    If p >= a And p <= b Then Exit Function
    ' 600 characters: some lines before and after what is on the screen
    If p >= a - 600 And p <= b + 600 Then
        NearShown = 1
    Else
        NearShown = 0
    End If
    Exit Function
Fail:
    NearShown = 2
End Function

' Is the thing at this point of the screen the picture of page n?
Private Function PictureAt(ByVal win As Object, ByVal n As Long, ByVal x As Long, ByVal y As Long) As Boolean
    Dim o As Object, p As Long
    On Error GoTo Fail
    Set o = win.RangeFromPoint(x, y)
    If o Is Nothing Then Exit Function
    If TypeName(o) = "Range" Then
        ' (Word names the text next to a picture when the picture cannot be picked, e.g. while it is selected)
        If o.StoryType <> mRng(n).StoryType Then Exit Function
        p = o.Start
        PictureAt = (p >= mRng(n).Start - 1 And p <= mRng(n).End + 1)
    Else
        PictureAt = (AreaPage(CStr(o.Title)) = n)
    End If
    Exit Function
Fail:
End Function

' The middle of the part of a rectangle (screen pixels) that the text window hG shows.
Private Sub ShownMiddle(ByVal hG As LongPtr, ByVal l As Long, ByVal t As Long, ByVal w As Long, ByVal h As Long, ByRef x As Long, ByRef y As Long)
    Dim rc As RECT_T, x1 As Long, y1 As Long, x2 As Long, y2 As Long
    GetWindowRect hG, rc
    x1 = l
    If rc.Left > x1 Then x1 = rc.Left
    y1 = t
    If rc.Top > y1 Then y1 = rc.Top
    x2 = l + w
    If rc.Right < x2 Then x2 = rc.Right
    y2 = t + h
    If rc.Bottom < y2 Then y2 = rc.Bottom
    x = (x1 + x2) \ 2
    y = (y1 + y2) \ 2
End Sub

' The quick look of most beats of the timer: is every page still exactly where the last full look found it?
' (Then nothing scrolled, zoomed, was resized or edited above a page.)
Private Function StillThere() As Boolean
    Dim n As Long, l As Long, t As Long, w As Long, h As Long, rc As RECT_T, anyOn As Boolean, a As Long, b As Long
    On Error GoTo Fail
    If Not mUp Then Exit Function
    If mFastWin Is Nothing Then Exit Function
    If mPaneN < 1 Then Exit Function
    If IsWindow(mPane(1)) = 0 Then Exit Function
    GetClientRect mPane(1), rc
    If rc.Right <> mFastRc.Right Or rc.Bottom <> mFastRc.Bottom Then Exit Function
    For n = 1 To mCount
        If Not mRng(n) Is Nothing Then
            If mOn(n) Then
                ' a page on the screen: its picture has the same place, and the picture is what is there
                anyOn = True
                If Not AreaRect(mFastWin, n, l, t, w, h) Then Exit Function
                If l <> mSx(n) Or t <> mSy(n) Or w <> mSw(n) Or h <> mSh(n) Then Exit Function
                If mState(n) <> 2 Or Not mShown(n) Then Exit Function
                If Not BoxInPlace(n) Then Exit Function
                ' (when the text of the window cannot be told: the sure way, which costs Word about 2 ms)
                If Not mSpanOk Then
                    If Not PictureAt(mFastWin, n, mCx(n), mCy(n)) Then Exit Function
                End If
            End If
        End If
    Next n
    If mSpanOk Then
        If anyOn Then
            ' ... and the window still begins with the same character: it was not scrolled far away, where
            ' Word would name the old place again (asking for one corner costs Word about 0.3 ms)
            GetWindowRect mPane(1), rc
            If TextAt(mFastWin, rc.Left + 3, rc.Top + 3) <> mTopA Then Exit Function
        Else
            ' no page on the screen: the window still shows the same text (then none has come into sight)
            If Not ShownSpan(mFastWin, a, b) Then Exit Function
            If a <> mSpanA Or b <> mSpanB Then Exit Function
        End If
    ElseIf Not anyOn Then
        Exit Function
    End If
    StillThere = True
    Exit Function
Fail:
End Function

' Brings the views in line with what the window of the document shows now. Called by events and by the timer.
Public Sub DhSync(ByVal why As String)
    Dim win As Object, n As Long, vt As Long, hTop As LongPtr, hG As LongPtr
    Dim l As Long, t As Long, w As Long, h As Long, moved As Boolean, settled As Boolean, anyOn As Boolean
    Dim a As POINT_T, clip As RECT_T, t0 As Double, isTick As Boolean, full As Boolean, cx As Long, cy As Long
    Dim wasOk As Boolean, wasA As Long, jumped As Boolean, near As Long
    If mBusy Then Exit Sub
    mBusy = True
    mStopAsked = False
    On Error GoTo Fail
    isTick = (why = "tick")
    t0 = DhNowMs()
    If mPaused Then GoTo Done
    If Not LoadData() Then GoTo Done
    mResume = False
    If isTick And mFastOk Then
        ' most beats of the timer: nothing scrolled, zoomed or resized since the last full look - a quick
        ' look is enough (a full one follows after a short while in any case)
        If t0 - mFastAt < 700 Then
            If StillThere() Then
                DlFeed
                StartTick mFastCalm()
                DhPerfAdd 0, t0
                GoTo Done
            End If
        End If
    End If
    full = True
    mFastOk = False
    HostUp
    Set win = OwnWindow()
    If win Is Nothing Then
        HideAll
        StartTick True
        GoTo Done
    End If
    ' the views that show the text as it is laid out: 3 = print layout, 6 = web layout
    vt = win.View.Type
    If vt <> 3 And vt <> 6 Then
        HideAll
        StartTick True
        GoTo Done
    End If
    If NeedScan(isTick) Then ScanAreas
    If mAreaN = 0 Then
        HideAll
        StartTick True
        GoTo Done
    End If
    hTop = win.hWnd
    If hTop <> mTop Then
        DropBoxes
        mTop = hTop
        FindPanes hTop
        For n = 1 To mPaneN
            SweepBoxes mPane(n)
        Next n
    ElseIf Not isTick Or mPaneN = 0 Then
        FindPanes hTop
    ElseIf IsWindow(mPane(1)) = 0 Then
        FindPanes hTop
    End If
    If mPaneN = 0 Then
        HideAll
        StartTick True
        GoTo Done
    End If
    settled = True
    ' Where Word says a picture is, is believed without more ado while the window moves on in small steps from
    ' a look that found the picture; when the picture comes into sight, or the window jumped, the text at that
    ' place of the screen has to be the picture.
    wasOk = mSpanOk
    wasA = mSpanA
    mSpanOk = ShownSpan(win, mSpanA, mSpanB, mTopA)
    jumped = True
    If wasOk And mSpanOk Then jumped = (Abs(mSpanA - wasA) > 2000)
    For n = 1 To mCount
        If Not mRng(n) Is Nothing Then
            hG = 0
            near = NearShown(n, mSpanOk, mSpanA, mSpanB)
            ' (a picture next to the window for which Word had no place: not asked again while the window
            ' shows the same text - in web layout that question takes Word 20 ms)
            If near = 1 Then
                If mMissA(n) = mSpanA + 1 And mMissB(n) = mSpanB + 1 Then near = 0
            End If
            If near <> 0 Then
                If AreaRect(win, n, l, t, w, h) Then
                    hG = PaneFor(l, t, w, h)
                    If hG <> 0 Then
                        ShownMiddle hG, l, t, w, h, cx, cy
                        If jumped Or Not mOn(n) Then
                            If Not PictureAt(win, n, cx, cy) Then hG = 0
                        End If
                    End If
                    mMissA(n) = 0
                ElseIf near = 1 Then
                    mMissA(n) = mSpanA + 1
                    mMissB(n) = mSpanB + 1
                End If
            End If
            If hG <> 0 Then
                mOn(n) = True
                mSx(n) = l
                mSy(n) = t
                mSw(n) = w
                mSh(n) = h
                mCx(n) = cx
                mCy(n) = cy
                anyOn = True
                a.x = l
                a.y = t
                ScreenToClient hG, a
                GetClientRect hG, clip
                If PlacePage(n, hG, a.x, a.y, w, h, clip) Then moved = True
                If mStopAsked Then GoTo Done
                If Not (mShown(n) And mState(n) = 2) Then
                    If mState(n) >= 0 Then settled = False
                End If
            Else
                mOn(n) = False
                HidePage n
            End If
        End If
    Next n
    If moved Then
        mMoved = True
        mMovedAt = Timer
    ElseIf settled Then
        ' every page is in place and has loaded: until something moves, the quick look will do
        GetClientRect mPane(1), mFastRc
        Set mFastWin = win
        mFastAt = DhNowMs()
        mFastOk = True
    End If
    DlFeed
    StartTick (Not anyOn)
Done:
    mBusy = False
    If full Then DhPerfAdd 1, t0
    If mStopAsked Then DhDown
    Exit Sub
Fail:
    If why <> "tick" Then LogIt "sync-err " & why & " " & Err.Number & " " & Err.Description
    mBusy = False
    If mStopAsked Then DhDown
End Sub

' True when no page is on the screen (the beat of the timer can be calmer).
Private Function mFastCalm() As Boolean
    Dim n As Long
    mFastCalm = True
    For n = 1 To mCount
        If mOn(n) Then
            mFastCalm = False
            Exit Function
        End If
    Next n
End Function

' Messages of the pages and of the engine (modDocWv2 hands them over outside the engine's own handlers).
Public Sub DhWvMsg(ByVal page As Long, ByVal c As String, ByVal a As String)
    Dim la As String
    On Error Resume Next
    If Not mUp Then Exit Sub
    If page < 1 Or page > mCount Then Exit Sub
    If c = "ready" Then
        If mState(page) = 1 Then
            mState(page) = 2
            LogIt "ready " & page & " (" & Format$(Since(mSince(page)), "0.00") & " s, window " & a & " px wide)"
            ' the zoom is set once more now that the page is there
            If mZoomF(page) > 0 Then WvZoom page, mZoomF(page)
            DhSync "ready"
        End If
    ElseIf c = "err" Then
        If Len(mErr(page)) < 600 Then mErr(page) = mErr(page) & Left$(a, 240) & " | "
    ElseIf c = "open" Then
        ' a link that asks for a new window, or one that leads out of the page's own files
        la = LCase$(a)
        If InStr(1, la, DH_HOST_TLD & "/", vbBinaryCompare) > 0 And Left$(la, 8) = "https://" And InStr(9, la, "/", vbBinaryCompare) > InStr(1, la, DH_HOST_TLD, vbBinaryCompare) Then
            ' another file of the same page: it opens in the view itself
            WvGo page, a
        ElseIf Left$(la, 7) = "http://" Or Left$(la, 8) = "https://" Or Left$(la, 7) = "mailto:" Then
            If DhEnv("DOCHTML_NOOPEN") = "1" Then
                LogIt "open (not opened) " & Left$(a, 200)
            Else
                ShellExecuteW 0, StrPtr("open"), StrPtr(a), 0, 0, 1
            End If
        End If
    ElseIf Left$(c, 3) = "wd." Then
        DlMsg page, c, a
    End If
End Sub

' ---- what modDocLink needs of the views

Public Sub DhPost(ByVal n As Long, ByVal s As String)
    On Error Resume Next
    If mUp Then WvPost n, s
End Sub

Public Function DhShown(ByVal n As Long) As Boolean
    On Error Resume Next
    If mUp Then DhShown = (mShown(n) And mState(n) = 2)
End Function

Public Function DhLoaded(ByVal n As Long) As Boolean
    On Error Resume Next
    If mUp Then DhLoaded = (mState(n) = 2)
End Function

' The keyboard goes back to the text of the document (a page asked for it: Esc).
Public Sub DhFocusDoc(ByVal n As Long)
    On Error Resume Next
    If Not mUp Then Exit Sub
    If mBoxHost(n) <> 0 Then SetFocusApi mBoxHost(n)
End Sub

' A page asks for another height (CSS px of its own layout): its picture, and with it the page, becomes that
' high. The text of the document moves with it, as with any picture.
Public Function DhResize(ByVal n As Long, ByVal cssH As Double) As Boolean
    Dim ils As Object, css As Double, newH As Single, maxH As Single, was As Boolean
    On Error GoTo Fail
    If Not mUp Then Exit Function
    Set ils = mIls(n)
    If ils Is Nothing Then Exit Function
    If mMode(n) = "fluid" Then
        css = CDbl(ils.Width) * 96# / 72#
    Else
        css = mCw(n)
    End If
    If css < 1 Or cssH < 8 Then Exit Function
    newH = CSng(cssH / css * CDbl(ils.Width))
    ' never higher than the text area of a page: Word would push the picture off the page
    maxH = ThisDocument.PageSetup.PageHeight - ThisDocument.PageSetup.TopMargin - ThisDocument.PageSetup.BottomMargin - 24
    If maxH > 72 And newH > maxH Then newH = maxH
    If Abs(newH - ils.Height) < 0.75 Then
        DhResize = True
        Exit Function
    End If
    ' A page that fits itself to its content does not make the document one that has to be saved: a person
    ' who only opened and read it is not asked to save. (The height is found again at the next opening.)
    was = ThisDocument.Saved
    ' 0 = the height changes without the width
    ils.LockAspectRatio = 0
    ils.Height = newH
    If was Then ThisDocument.Saved = True
    mPtH(n) = newH
    mFastOk = False
    mMoved = True
    mMovedAt = Timer
    DhResize = True
    Exit Function
Fail:
End Function

' ---- the still pictures

Private Function AutoSaves() As Boolean
    Dim d As Object
    On Error GoTo Fail
    Set d = ThisDocument
    AutoSaves = CBool(d.AutoSaveOn)
    Exit Function
Fail:
End Function

' What page n shows now, as a PNG file of pxW pixels width; "" when it could not be drawn. The page is drawn
' anew at that size by the engine, whatever size it has on the screen (paper needs more pixels than a window).
Private Function DrawPage(ByVal n As Long, ByVal pxW As Long, ByRef sig As String) As String
    Dim r As String, k1 As Long, k2 As Long, b() As Byte, nb As Long, file As String, scl As Double, vw As String
    Dim cssW As Double, cssH As Double, p As String
    On Error GoTo Fail
    ' the size of the page in its own CSS px
    vw = WvEval(n, "window.innerWidth+'x'+window.innerHeight", 3)
    vw = Replace(vw, """", "")
    k1 = InStr(1, vw, "x", vbBinaryCompare)
    If k1 < 2 Then Exit Function
    cssW = Val(Left$(vw, k1 - 1))
    cssH = Val(Mid$(vw, k1 + 1))
    If cssW < 16 Or cssH < 16 Then Exit Function
    scl = CDbl(pxW) / cssW
    If scl > 4 Then scl = 4
    If scl < 0.5 Then scl = 0.5
    p = "{""format"":""png"",""fromSurface"":true,""captureBeyondViewport"":false,""clip"":{""x"":0,""y"":0,""width"":" & Trim$(Str$(cssW)) & ",""height"":" & Trim$(Str$(cssH)) & ",""scale"":" & Trim$(Str$(Round(scl, 4))) & "}}"
    r = WvCdp(n, "Page.captureScreenshot", p, 12)
    k1 = InStr(1, r, """data"":""", vbBinaryCompare)
    If k1 = 0 Then Exit Function
    k1 = k1 + 8
    k2 = InStr(k1, r, """", vbBinaryCompare)
    If k2 <= k1 Then Exit Function
    r = Mid$(r, k1, k2 - k1)
    ' the same drawing as last time: nothing to renew
    sig = Len(r) & ":" & Left$(r, 64) & Mid$(r, Len(r) \ 2, 96) & Right$(r, 64)
    nb = DhB64(r, b)
    If nb < 100 Then Exit Function
    file = CacheRoot() & "\dhpic_" & mDocId & "_" & n & ".png"
    If Not DhWriteBytes(file, b, nb) Then Exit Function
    DrawPage = file
    Exit Function
Fail:
End Function

' The still picture of every page that is loaded becomes what the page shows now. Returns how many pictures
' changed. (A page that was never scrolled into sight has not run: its picture is still right.)
Private Function PicApply() As Long
    Dim n As Long, file As String, sig As String, ils As Object, rng As Object, w As Single, h As Single
    Dim ttl As String, alt As String, nu As Object, was As Boolean, rec As Object, started As Boolean
    On Error Resume Next
    If Not mUp Then Exit Function
    If DhOption("pic=keep") Then Exit Function
    was = mBusy
    mBusy = True
    For n = 1 To mCount
        If mState(n) = 2 And Not mIls(n) Is Nothing And mKind(n) <> "url" Then
            sig = ""
            file = DrawPage(n, 1920, sig)
            If Len(file) > 0 And sig <> mPicSig(n) Then
                Set ils = mIls(n)
                Err.Clear
                w = ils.Width
                h = ils.Height
                ttl = ils.Title
                alt = ils.AlternativeText
                Set rng = ils.Range
                If Err.Number = 0 And Len(ttl) > 0 Then
                    If Not started Then
                        ' one step for "undo", whatever the number of pictures
                        Set rec = Application.UndoRecord
                        rec.StartCustomRecord "HTML"
                        started = True
                    End If
                    Set nu = Nothing
                    Set nu = ThisDocument.InlineShapes.AddPicture(file, False, True, rng)
                    If Not nu Is Nothing Then
                        ' the new picture stands before the old one; the old one goes
                        ils.Delete
                        nu.LockAspectRatio = 0
                        nu.Width = w
                        nu.Height = h
                        nu.Title = ttl
                        nu.AlternativeText = alt
                        Set mIls(n) = nu
                        Set mRng(n) = nu.Range
                        mPicSig(n) = sig
                        mPicSets = mPicSets + 1
                        PicApply = PicApply + 1
                    End If
                End If
            ElseIf Len(file) > 0 Then
                mPicSig(n) = sig
            End If
        End If
    Next n
    If started Then rec.EndCustomRecord
    mFastOk = False
    mBusy = was
End Function

' Renews the still pictures now (for other macros and for tests). Returns how many changed.
Public Function DocHtml_UpdatePictures() As Long
    On Error Resume Next
    DocHtml_UpdatePictures = PicApply()
End Function

' ---- for tests and troubleshooting (Application.Run "DocHtml_Status" ...)

Public Function DocHtml_Status() As String
    Dim s As String, n As Long
    On Error Resume Next
    LoadData
    s = "doc-html " & DH_VERSION & " pages=" & mCount & " up=" & mUp & " paused=" & mPaused & " engineBad=" & mEngineBad & " areas=" & mAreaN & " tickMs=" & mTickMs & " why=" & WvWhy
    If mUp Then
        For n = 1 To mCount
            s = s & vbLf & "page " & n & ": state=" & mState(n) & " shown=" & mShown(n) & " on=" & mOn(n) & " rect=" & mFx(n) & "," & mFy(n) & " " & mFw(n) & "x" & mFh(n) & " zoom=" & Format$(mZoomF(n), "0.000") & " err=" & mErr(n)
        Next n
    End If
    DocHtml_Status = s & vbLf & mLog
End Function

' "<state> <shown> <on screen>" of page n: state 0 not started, 1 loading, 2 loaded, -1 cannot be shown.
Public Function DocHtml_State(ByVal n As Long) As String
    On Error Resume Next
    If Not mUp Or n < 1 Or n > mCount Then
        DocHtml_State = "0 False False"
        Exit Function
    End If
    DocHtml_State = mState(n) & " " & mShown(n) & " " & mOn(n)
End Function

' Where the view of page n is: "x y w h" of the whole page in pixels of its text window, then the part shown.
Public Function DocHtml_Rect(ByVal n As Long) As String
    Dim rc As RECT_T
    On Error Resume Next
    If Not mUp Or n < 1 Or n > mCount Then Exit Function
    If mBox(n) <> 0 Then GetWindowRect mBox(n), rc
    DocHtml_Rect = mFx(n) & " " & mFy(n) & " " & mFw(n) & " " & mFh(n) & " | " & mVx(n) & " " & mVy(n) & " " & mVw(n) & " " & mVh(n) & " | screen " & rc.Left & " " & rc.Top & " " & (rc.Right - rc.Left) & " " & (rc.Bottom - rc.Top) & " | pic " & mSx(n) & " " & mSy(n) & " " & mSw(n) & " " & mSh(n)
End Function

Public Function DocHtml_Eval(ByVal n As Long, ByVal code As String) As String
    On Error Resume Next
    If Not mUp Then Exit Function
    DocHtml_Eval = WvEval(n, code, 8)
End Function

Public Function DocHtml_Snap(ByVal n As Long, ByVal file As String) As String
    On Error Resume Next
    If Not mUp Then Exit Function
    DocHtml_Snap = CStr(WvSnap(n, file))
End Function

' For tests: the answer of "how long ago was the last input" (ms; a negative value: the real one again).
Public Function DocHtml_TestInput(ByVal ms As Double) As String
    mFakeOn = (ms >= 0)
    mFakeAgo = ms
    DocHtml_TestInput = "ok"
End Function

#End If
