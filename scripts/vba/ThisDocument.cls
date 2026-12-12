' DOCHTML-BD: the document starts its pages when it is opened (see modDocHtml).

Option Explicit

Private Sub Document_Open()
    On Error Resume Next
    DocHtml_Start
End Sub

Private Sub Document_Close()
    On Error Resume Next
    DhClosing
End Sub

Private Sub Document_ContentControlOnExit(ByVal ContentControl As ContentControl, Cancel As Boolean)
    On Error Resume Next
    DlPoke
End Sub
