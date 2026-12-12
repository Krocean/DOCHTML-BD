' DOCHTML-BD: the events of Word the pages need (see modDocHtml).

Option Explicit

Public WithEvents App As Application

Private Sub App_WindowSelectionChange(ByVal Sel As Selection)
    On Error Resume Next
    DhEvent "select"
    DhHint
End Sub

Private Sub App_WindowBeforeDoubleClick(ByVal Sel As Selection, Cancel As Boolean)
    On Error Resume Next
    If DhDoubleClick() Then Cancel = True
End Sub

Private Sub App_DocumentBeforeSave(ByVal Doc As Document, SaveAsUI As Boolean, Cancel As Boolean)
    On Error Resume Next
    If Doc Is ThisDocument Then DhBeforeSave
End Sub

Private Sub App_DocumentBeforePrint(ByVal Doc As Document, Cancel As Boolean)
    On Error Resume Next
    If Doc Is ThisDocument Then DhBeforePrint
End Sub

Private Sub App_DocumentBeforeClose(ByVal Doc As Document, Cancel As Boolean)
    On Error Resume Next
    If Doc Is ThisDocument Then DhClosing
End Sub

Private Sub App_WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
    On Error Resume Next
    DhEvent "activate"
End Sub

Private Sub App_WindowDeactivate(ByVal Doc As Document, ByVal Wn As Window)
    On Error Resume Next
    DhEvent "deactivate"
End Sub

Private Sub App_WindowSize(ByVal Doc As Document, ByVal Wn As Window)
    On Error Resume Next
    DhEvent "size"
End Sub

Private Sub App_DocumentChange()
    On Error Resume Next
    DhEvent "change"
End Sub
