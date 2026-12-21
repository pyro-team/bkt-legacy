VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TriggerInvalidate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public WithEvents PPTEvent As Application
Attribute PPTEvent.VB_VarHelpID = -1

Public Ribbon As IRibbonUI


Private Sub PPTEvent_SlideSelectionChanged(ByVal sldRange As SlideRange)
    On Error GoTo ErrHandler
    If Ribbon Is Nothing Then Exit Sub
    Ribbon.Invalidate
    Exit Sub
ErrHandler:
    LogVbaError "PPTEvent_SlideSelectionChanged", Err.Number, Err.Description
End Sub

Private Sub PPTEvent_WindowActivate(ByVal pres As Presentation, ByVal Wn As DocumentWindow)
    On Error GoTo ErrHandler
    If Ribbon Is Nothing Then Exit Sub
    Ribbon.Invalidate
    Exit Sub
ErrHandler:
    LogVbaError "PPTEvent_WindowActivate", Err.Number, Err.Description
End Sub

Private Sub PPTEvent_PresentationOpen(ByVal pres As Presentation)
    On Error GoTo ErrHandler
    If Ribbon Is Nothing Then Exit Sub
    Ribbon.Invalidate
    Exit Sub
ErrHandler:
    LogVbaError "PPTEvent_PresentationOpen", Err.Number, Err.Description
End Sub

Private Sub PPTEvent_NewPresentation(ByVal pres As Presentation)
    On Error GoTo ErrHandler
    If Ribbon Is Nothing Then Exit Sub
    Ribbon.Invalidate
    Exit Sub
ErrHandler:
    LogVbaError "PPTEvent_NewPresentation", Err.Number, Err.Description
End Sub

Private Sub PPTEvent_WindowSelectionChange(ByVal sel As Selection)
    On Error GoTo ErrHandler
    If Ribbon Is Nothing Then Exit Sub
    Ribbon.Invalidate
    Exit Sub
ErrHandler:
    LogVbaError "PPTEvent_WindowSelectionChange", Err.Number, Err.Description
End Sub
