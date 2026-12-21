Attribute VB_Name = "ToolboxRibbon"
Option Explicit
Public myRibbon As IRibbonUI

Private ConvertPointsToCentimeters As Boolean

Private oTrigger As TriggerInvalidate

Private AdjustmentValue As Integer
Private SplitRowsCols As Integer
Private SplitSep As Single
Private LinkTextMargins As Boolean


' Initialisierung nach dem Laden des Ribbons
Sub ribbonLoaded(Ribbon As IRibbonUI)
    Dim errorLoggingSetting As String
    Dim locPinSetting As String

    errorLoggingSetting = GetBktSetting("Diagnostics", "ErrorLogging", "0")
    ErrorLoggingEnabled = (errorLoggingSetting = "1" Or StrComp(errorLoggingSetting, "True", vbTextCompare) = 0 Or StrComp(errorLoggingSetting, "Wahr", vbTextCompare) = 0)
    Set myRibbon = Ribbon

    On Error GoTo Err_Handler

    ConvertPointsToCentimeters = True

    locPinSetting = GetBktSetting("General", "LocPin", "1")
    Select Case locPinSetting
    Case "2"
        ScaleFrom = msoScaleFromMiddle
    Case "3"
        ScaleFrom = msoScaleFromBottomRight
    Case Else
        ScaleFrom = msoScaleFromTopLeft
    End Select

    KeysEnabled = IsMacScriptFileAccessible()

    AdjustmentValue = 1
    SplitRowsCols = 2
    SplitSep = CentimetersToPoints(0.2)
    LinkTextMargins = False

    Set oTrigger = New TriggerInvalidate
    Set oTrigger.Ribbon = myRibbon
    Set oTrigger.PPTEvent = Application

Exit Sub
Err_Handler:
    LogVbaError "ribbonLoaded", Err.Number, Err.Description
End Sub

Public Sub ShowErrorLog(control As IRibbonControl)
    Dim logPath As String

    If Not ErrorLoggingEnabled Then
        MsgBox "Enable error logging first.", vbInformation, "BKT Legacy error log"
        Exit Sub
    End If

    logPath = GetVbaErrorLogPath()
    If Not LogVbaError("ShowErrorLog", 0, "Test line requested from the Info menu.") Then GoTo ShowPath

    On Error GoTo ShowPath
    ActivePresentation.FollowHyperlink Address:=logPath, NewWindow:=True
    Exit Sub

ShowPath:
    If Len(logPath) = 0 Then logPath = "Could not determine the system temporary folder."
    MsgBox "Error log: " & logPath, vbInformation, "BKT Legacy error log"
End Sub

' Funktion zum Neu-Laden der Ribbon-Werte
Sub ReloadValues(control As IRibbonControl)
    If myRibbon Is Nothing Then Exit Sub
    myRibbon.Invalidate
End Sub

Sub isVisibleWin(control As IRibbonControl, ByRef Visible)
    #If Mac Then
        Visible = False
    #Else
        Visible = True
    #End If
End Sub

Sub isVisibleMac(control As IRibbonControl, ByRef Visible)
    #If Mac Then
        Visible = True
    #Else
        Visible = False
    #End If
End Sub


Sub GetLabelValue(control As IRibbonControl, ByRef label)
    Dim ctlId As String

    On Error GoTo Err_Handler

    ctlId = control.Id

    Select Case ctlId
    Case "menu-RectCorner"
        label = "Wert " & AdjustmentValue & "/8"
    Case "lblxInfo"
        label = "BKT Legacy Toolbox v" & BKT_LEGACY_VERSION
    End Select

Exit Sub
Err_Handler:
    label = "ERROR"
End Sub

Sub isEnabled(control As IRibbonControl, ByRef enabled)
    Dim ctlId As String
    Dim shpRange As ShapeRange
    Dim firstShp As Shape
    Dim shapeCount As Long
'    Dim sldRange As SlideRange

    On Error GoTo Err_Handler

    ctlId = NormalizeShapePropertyControlId(control.Id)
    Set shpRange = GetActiveShapeRange()
    If Not shpRange Is Nothing Then
        shapeCount = shpRange.Count
        If shapeCount > 0 Then Set firstShp = shpRange(1)
    End If

    Select Case ctlId
    Case "actUpdateAgenda", "actRemoveAgenda"
        'Set oAgenda = New ToolboxAgenda
        'enabled = oAgenda.CanUpdateAgenda
        enabled = True
    Case "btnSendSelectionAsAttachment", "btnSelectedSlidesSaveAs"
        enabled = True
'        Set sldRange = GetActiveSlideRange()
'        enabled = Not sldRange Is Nothing

    Case Else
        ' Enabled-Status von Selection abhängig
        If shpRange Is Nothing Then
            enabled = False
        Else
            Select Case ctlId
            Case "ebVSep", "ebHSep", "actJoinShapesWithText", "actSplitSameWidth", "actSplitSameHeight", "actSplitSwap"
                ' Enabled bei Selection-Count > 1
                enabled = (shapeCount > 1)

            Case "actHConnect", "actVConnect", "actTextIntoShape"
                ' Enabled bei Selection-Count = 2
                enabled = (shapeCount = 2)

            Case "actPickupShapeBounds"
                enabled = (shapeCount > 0)

            Case "actApplyShapePosition", "actApplyShapeSize"
                enabled = (shapeCount > 0 And HasPickedShapeBounds())

            Case "ebRectCorner"
                enabled = (Not firstShp Is Nothing And firstShp.Adjustments.Count >= AdjustmentValue)

            Case "ebMarginLeft", "ebMarginRight", "ebMarginTop", "ebMarginBottom", _
                 "ebParIndentFirst", "ebParIndentLeft", "ebParIndentRight", _
                 "ebParPreSep", "ebParPostSep", "ebParWithin", _
                 "cbWordWrap", "cbWordWrap2", "cbAutoSize", "cbAutoSize2", "actCopyShapeTexts", _
                 "toggleTextMarginsEqual"
                enabled = SelectionContainsTextFrame(shpRange)

            Case Else
                If Left(ctlId, 2) = "eb" Then
                    ' Enabled bei Textboxen, wenn Wert nicht-leer
                    enabled = (GetEditBoxValueForShapeRange(ctlId, shpRange) <> "")
                'ElseIf Left(ctlId, 3) = "act" Then
                '    ' Enabled bei Selection-Count = 1
                '    enabled = True
                Else
                    ' Enabled bei Selection-Count >= 1
                    enabled = (shapeCount > 0)
                End If
            End Select
        End If
    End Select

Exit Sub
Err_Handler:
    LogVbaError "isEnabled " & ctlId, Err.Number, Err.Description
    enabled = False
End Sub



' Initialisierungsfunktion für CheckBoxen
' Gibt anhand der control.id den Pressed-Status der Ceckboxen zurueck
Function cbValue_init(control As IRibbonControl, ByRef returnedVal) As Boolean
    Dim shpRange As ShapeRange
    Dim firstShp As Shape

    On Error GoTo Err_Handler

    Select Case control.Id
    ' RoundCorner
    Case "menu-RectCorner-t1"
        returnedVal = (AdjustmentValue = 1)
        Exit Function
    Case "menu-RectCorner-t2"
        returnedVal = (AdjustmentValue = 2)
        Exit Function
    Case "menu-RectCorner-t3"
        returnedVal = (AdjustmentValue = 3)
        Exit Function
    Case "menu-RectCorner-t4"
        returnedVal = (AdjustmentValue = 4)
        Exit Function
    Case "menu-RectCorner-t5"
        returnedVal = (AdjustmentValue = 5)
        Exit Function
    Case "menu-RectCorner-t6"
        returnedVal = (AdjustmentValue = 6)
        Exit Function
    Case "menu-RectCorner-t7"
        returnedVal = (AdjustmentValue = 7)
        Exit Function
    Case "menu-RectCorner-t8"
        returnedVal = (AdjustmentValue = 8)
        Exit Function

    ' Locpin
    Case "toggleLocPin1"
        returnedVal = (ScaleFrom = msoScaleFromTopLeft)
        Exit Function
    Case "toggleLocPin2"
        returnedVal = (ScaleFrom = msoScaleFromMiddle)
        Exit Function
    Case "toggleLocPin3"
        returnedVal = (ScaleFrom = msoScaleFromBottomRight)
        Exit Function
    Case "toggleMacKeys"
        returnedVal = KeysEnabled
        Exit Function
    Case "toggleErrorLogging"
        returnedVal = ErrorLoggingEnabled
        Exit Function
    Case "toggleTextMarginsEqual"
        returnedVal = LinkTextMargins
        Exit Function
    End Select

    Set shpRange = GetActiveShapeRange()
    If shpRange Is Nothing Then
        returnedVal = False
    Else
        Set firstShp = shpRange(1)
        Select Case control.Id
        ' Textboxen
        Case "cbWordWrap", "cbWordWrap2"
            returnedVal = (firstShp.TextFrame.WordWrap = msoTrue)
        Case "cbAutoSize", "cbAutoSize2"
            returnedVal = (firstShp.TextFrame.AutoSize = ppAutoSizeShapeToFitText)
        ' Shapes
        Case "cbLockAspectRatio", "cbLockAspectRatio2"
            returnedVal = (firstShp.LockAspectRatio = msoTrue)
        End Select
    End If

Exit Function
Err_Handler:
    cbValue_init = returnedVal
End Function


' Funktion für Änderungen an Checkboxen
' Zu control.id gehörige Eigenschaft wird an dem Pressed-Status der Checkbox angepasst
Sub cbValue_onChange(control As IRibbonControl, pressed As Boolean)
    Dim shp As Shape
    Dim shpRange As ShapeRange

    On Error GoTo Err_Handler

    Select Case control.Id
    ' RoundCorner
    Case "menu-RectCorner-t1"
        AdjustmentValue = 1
    Case "menu-RectCorner-t2"
        AdjustmentValue = 2
    Case "menu-RectCorner-t3"
        AdjustmentValue = 3
    Case "menu-RectCorner-t4"
        AdjustmentValue = 4
    Case "menu-RectCorner-t5"
        AdjustmentValue = 5
    Case "menu-RectCorner-t6"
        AdjustmentValue = 6
    Case "menu-RectCorner-t7"
        AdjustmentValue = 7
    Case "menu-RectCorner-t8"
        AdjustmentValue = 8

    ' Locpin
    Case "toggleLocPin1"
        ScaleFrom = msoScaleFromTopLeft
        Call SaveBktSetting("General", "LocPin", "1")
    Case "toggleLocPin2"
        ScaleFrom = msoScaleFromMiddle
        Call SaveBktSetting("General", "LocPin", "2")
    Case "toggleLocPin3"
        ScaleFrom = msoScaleFromBottomRight
        Call SaveBktSetting("General", "LocPin", "3")

    Case "toggleMacKeys"
        SetKeysEnabled (pressed)
    Case "toggleErrorLogging"
        ErrorLoggingEnabled = pressed
        Call SaveBktSetting("Diagnostics", "ErrorLogging", IIf(pressed, "1", "0"))
    Case "toggleTextMarginsEqual"
        LinkTextMargins = pressed

    Case Else:
        ' Alle Controls die selektierte Shapes benötigen
        Set shpRange = GetActiveShapeRange()
        If shpRange Is Nothing Then Exit Sub

        For Each shp In shpRange
            Select Case control.Id
            ' Textboxen
            Case "cbWordWrap", "cbWordWrap2"
                shp.TextFrame.WordWrap = CInt(pressed)
            Case "cbAutoSize", "cbAutoSize2"
                shp.TextFrame.AutoSize = Abs(CInt(pressed))
            ' Shapes
            Case "cbLockAspectRatio", "cbLockAspectRatio2"
                shp.LockAspectRatio = CInt(pressed)
            End Select
        Next
    End Select
    myRibbon.Invalidate

Exit Sub
Err_Handler:
End Sub


' Initialisierungsfunktion für TextBoxen
' Liefert Wert zu control.id, der in den Ribbon-Textboxen angezeigt wird
Sub ebPixelValue_init(control As IRibbonControl, ByRef returnedVal)
    Dim shpRange As ShapeRange

    On Error GoTo Err_Handler

    Select Case control.Id
        ' Split Multiply
        Case "ebSplitRows"
            returnedVal = SplitRowsCols
        Case "ebSplitSep"
            returnedVal = Round(PointsToCentimeters(SplitSep), 2)
        Case Else
            Set shpRange = GetActiveShapeRange()
            If shpRange Is Nothing Then
                returnedVal = ""
            Else
                returnedVal = GetEditBoxValueForShapeRange(control.Id, shpRange)
            End If
    End Select

Exit Sub
Err_Handler:
    LogVbaError "ebPixelValue_init", Err.Number, Err.Description
    returnedVal = ""
End Sub

Private Function GetEditBoxValueForShapeRange(ByVal ctlId As String, ByVal shpRange As ShapeRange) As String
    Dim returnedVal As String
    Dim shps As Variant
    Dim firstShp As Shape
    Dim shapeCount As Long
    Dim numericValue As Single

    On Error GoTo Err_Handler

    If shpRange Is Nothing Then
        GetEditBoxValueForShapeRange = ""
        Exit Function
    End If

    shapeCount = shpRange.Count
    If shapeCount = 0 Then
        GetEditBoxValueForShapeRange = ""
        Exit Function
    End If
    Set firstShp = shpRange(1)

    Select Case ctlId
        ' Objektabstand
        Case "ebVSep"
            If shapeCount >= 2 Then
                shps = ShapeRangeSortedByTop(shpRange)
                returnedVal = shps(2).Top - shps(1).Top - shps(1).Height
                If returnedVal <> "" And ConvertPointsToCentimeters Then returnedVal = Round(PointsToCentimeters(returnedVal), 2)
            End If
        Case "ebHSep"
            If shapeCount >= 2 Then
                shps = ShapeRangeSortedByLeft(shpRange)
                returnedVal = shps(2).Left - shps(1).Left - shps(1).Width
                If returnedVal <> "" And ConvertPointsToCentimeters Then returnedVal = Round(PointsToCentimeters(returnedVal), 2)
            End If

        Case Else
            If TryGetShapePropertyValue(firstShp, ctlId, numericValue) Then
                returnedVal = FormatShapePropertyValue(ctlId, numericValue)
            Else
                Debug.Print ctlId
            End If
    End Select
    GetEditBoxValueForShapeRange = returnedVal

Exit Function
Err_Handler:
    LogVbaError "GetEditBoxValueForShapeRange", Err.Number, Err.Description
    GetEditBoxValueForShapeRange = ""
End Function


' Funktion für Änderungen an Textboxen mit Integer-Werten
' Zu control.id gehörige Eigenschaft wird an dem Wert in der Textbox angepasst
Sub ebIntValue_onChange(control As IRibbonControl, text As String)
    Dim value As Integer
    Dim shp As Shape
    Dim shpRange As ShapeRange

    On Error GoTo Err_Handler

    value = CInt(text)

    ' Split Multiply
    If control.Id = "ebSplitRows" Then
        SplitRowsCols = Max(2, value)
        myRibbon.Invalidate
        Exit Sub
    End If

    Set shpRange = GetActiveShapeRange()
    If shpRange Is Nothing Then Exit Sub

    For Each shp In shpRange
        Select Case control.Id
        ' Rotation
        Case "ebRotation"
            shp.Rotation = ((value Mod 360) + 360) Mod 360
        ' Transparency
        Case "ebTranspFill"
            shp.Fill.Transparency = Min(100, Max(0, value / 100))
        Case "ebTranspLine"
            shp.Line.Transparency = Min(100, Max(0, value / 100))
        End Select
    Next
    myRibbon.Invalidate

Exit Sub
Err_Handler:
End Sub

' Funktion für Änderungen an Textboxen mit Pixel-Werten (Längen)
' Zu control.id gehörige Eigenschaft wird an dem Wert in der Textbox angepasst
Sub ebPixelValue_onChange(control As IRibbonControl, text As String)
    Dim value As Single
    Dim shp As Shape
    Dim lastShp As Shape
    Dim shps As Variant
    Dim shpIdx As Integer
    Dim shpRange As ShapeRange
    Dim propertyCtlId As String

    On Error GoTo Err_Handler

    ' Split Multiply
    If control.Id = "ebSplitSep" Then
        SplitSep = CentimetersToPoints(Max(0, CSng(text)))
        myRibbon.Invalidate
        Exit Sub
    End If

    Set shpRange = GetActiveShapeRange()
    If shpRange Is Nothing Then Exit Sub
    propertyCtlId = NormalizeShapePropertyControlId(control.Id)

    Select Case propertyCtlId
    Case "ebHSep"
        shps = ShapeRangeSortedByLeft(shpRange)
    Case "ebVSep"
        shps = ShapeRangeSortedByTop(shpRange)
    Case Else
        Set shps = shpRange
    End Select

    value = ParseShapePropertyInputValue(propertyCtlId, text)
    If RequiresPointConversion(propertyCtlId) Then
        value = CentimetersToPoints(value)
    End If

    For shpIdx = 1 To shpRange.Count
        'For Each shp In ActiveWindow.Selection.ShapeRange
        Set shp = shps(shpIdx)
        Select Case propertyCtlId
        Case "ebVSep"
            If Not lastShp Is Nothing Then
                shp.Top = lastShp.Top + lastShp.Height + value
            End If
        Case "ebHSep"
            If Not lastShp Is Nothing Then
                shp.Left = lastShp.Left + lastShp.Width + value
            End If
        Case Else
            SetShapeSettingSingle shp, propertyCtlId, value
        End Select
        Set lastShp = shp
    Next
    myRibbon.Invalidate

Exit Sub
Err_Handler:
    LogVbaError "ebPixelValue_onChange", Err.Number, Err.Description
End Sub

' Funktionen zur Anpassung der Werte durch die Buttons
Sub IncreasePixelValue(control As IRibbonControl)
    ChangeValueBy control, 1
End Sub
Sub DecreasePixelValue(control As IRibbonControl)
    ChangeValueBy control, -1
End Sub

Sub ResetPixelValue(control As IRibbonControl)
    Dim shp As Shape
    Dim shps As Variant
    Dim shpIdx As Integer
    Dim lastShp As Shape
    Dim shpRange As ShapeRange
    Dim propertyCtlId As String
    Dim newSep As Single

    On Error GoTo Err_Handler
    BeginModifierKeySnapshot

    Set shpRange = GetActiveShapeRange()
    If shpRange Is Nothing Then GoTo Cleanup
    propertyCtlId = NormalizeShapePropertyControlId(control.Id)

    Select Case control.Id
    Case "resHSep"
        shps = ShapeRangeSortedByLeft(shpRange)
    Case "resVSep"
        shps = ShapeRangeSortedByTop(shpRange)
    Case Else
        Set shps = shpRange
    End Select

    newSep = 0
    If shpRange.Count >= 2 And IsControlKeyDown Then
        Select Case control.Id
        Case "resVSep"
            newSep = shps(2).Top - shps(1).Top - shps(1).Height
        Case "resHSep"
            newSep = shps(2).Left - shps(1).Left - shps(1).Width
        End Select
    End If

    For shpIdx = 1 To shpRange.Count
        'For Each shp In ActiveWindow.Selection.ShapeRange
        Set shp = shps(shpIdx)
        Select Case control.Id
        ' Objektabstand
        Case "resVSep"
            If Not lastShp Is Nothing Then
                shp.Top = lastShp.Top + lastShp.Height + newSep
            End If
        Case "resHSep"
            If Not lastShp Is Nothing Then
                shp.Left = lastShp.Left + lastShp.Width + newSep
            End If

        Case Else
            SetShapeSettingSingle shp, propertyCtlId, 0
        End Select
        Set lastShp = shp
    Next

    myRibbon.Invalidate

Cleanup:
    EndModifierKeySnapshot
    Exit Sub
Err_Handler:
    LogVbaError "ResetPixelValue", Err.Number, Err.Description
    EndModifierKeySnapshot
End Sub

' Zu control.id gehörige Eigenschaft wird um value erhöht/verringert
' Je nach control.id erfolgt Umrechnung von cm in punkte
' Bei nicht gedrückter control-taste wird ein Vielfaches von value verwendet
Private Sub ChangeValueBy(control As IRibbonControl, ByVal value As Integer)
    Dim shp As Shape
    Dim ptValue As Single
    Dim cmValue As Single
    Dim intValue As Single
    Dim shps As Variant
    Dim shpIdx As Integer
    Dim lastShp As Shape
    Dim newValue As Single
    Dim oldValue As Single
    Dim firstDelta As Single
    Dim shpRange As ShapeRange
    Dim propertyCtlId As String

    On Error GoTo Err_Handler
    BeginModifierKeySnapshot

    ptValue = value
    cmValue = value * 0.1
    intValue = value
    If IsShiftKeyDown Then
        ptValue = 10 * ptValue
        cmValue = 10 * cmValue
        intValue = 10 * intValue
    ElseIf Not IsControlKeyDown Then
        ptValue = 3 * ptValue
        cmValue = 2 * cmValue
        intValue = 5 * intValue
    End If

    ' Split Multiply
    Select Case control.Id
        Case "incSplitRows", "decSplitRows"
            SplitRowsCols = Max(2, SplitRowsCols + value)
            myRibbon.Invalidate
            GoTo Cleanup
        Case "incSplitSep", "decSplitSep"
            SplitSep = Max(0, CentimetersToPoints(Round(PointsToCentimeters(SplitSep), 1) + cmValue))
            myRibbon.Invalidate
            GoTo Cleanup
    End Select

    Set shpRange = GetActiveShapeRange()
    If shpRange Is Nothing Then GoTo Cleanup
    propertyCtlId = NormalizeShapePropertyControlId(control.Id)

    Select Case control.Id
    Case "incHSep", "decHSep"
        shps = ShapeRangeSortedByLeft(shpRange)
        oldValue = shps(2).Left - shps(1).Left - shps(1).Width
    Case "incVSep", "decVSep"
        shps = ShapeRangeSortedByTop(shpRange)
        oldValue = shps(2).Top - shps(1).Top - shps(1).Height
    Case Else
        ' cmValue
        Set shps = shpRange
        oldValue = GetShapeSettingSingle(shps(1), propertyCtlId)
    End Select

    Select Case control.Id
    Case "incParPreSep", "decParPreSep", "incParPostSep", "decParPostSep"
        newValue = Max(0, Round(oldValue) + ptValue)
    Case "incParWithin", "decParWithin"
        newValue = Max(0, Round(oldValue, 1) + cmValue)
    Case "incParIndentFirst", "decParIndentFirst"
        newValue = CentimetersToPoints(Round(PointsToCentimeters(oldValue), 1) + cmValue)
    Case "incRotation", "decRotation"
        If intValue = value * 10 Then
            'Make rotation big step 45 degree
            intValue = intValue * 4.5
        End If
        newValue = Round(oldValue) + intValue
    Case "incTranspFill", "decTranspFill", "incTranspLine", "decTranspLine"
        newValue = Min(oldValue + (intValue / 100), 1)
    Case "incHSep", "decHSep", "incVSep", "decVSep"
        newValue = CentimetersToPoints(Round(PointsToCentimeters(oldValue), 1) + cmValue)
    Case "decRectCorner", "incRectCorner"
        newValue = Round(oldValue, 1) + cmValue
    Case "incLineWeight", "decLineWeight"
        newValue = oldValue + (cmValue * 2.5)
    Case Else
        newValue = CentimetersToPoints(Max(0, Round(PointsToCentimeters(oldValue), 1) + cmValue))
    End Select

    firstDelta = newValue - oldValue
    Dim altDown As Boolean
    altDown = IsAltKeyDown

    If Not altDown And propertyCtlId <> "ebPosLeft" And propertyCtlId <> "ebPosTop" And propertyCtlId <> "ebPosRight" And propertyCtlId <> "ebPosBottom" Then
        If TrySetShapeRangePropertyValue(shpRange, propertyCtlId, newValue) Then
            myRibbon.Invalidate
            GoTo Cleanup
        End If
    End If

    For shpIdx = 1 To shpRange.Count
        'For Each shp In ActiveWindow.Selection.ShapeRange
        Set shp = shps(shpIdx)
        Select Case control.Id
        ' Objektabstand
        Case "incVSep", "decVSep"
            If Not lastShp Is Nothing Then
                shp.Top = lastShp.Top + lastShp.Height + newValue
            End If
        Case "incHSep", "decHSep"
            If Not lastShp Is Nothing Then
                shp.Left = lastShp.Left + lastShp.Width + newValue
            End If
        Case Else
            If Not altDown Then
                SetShapeSettingSingle shp, propertyCtlId, newValue
            Else
                oldValue = GetShapeSettingSingle(shp, propertyCtlId)
                SetShapeSettingSingle shp, propertyCtlId, oldValue + firstDelta
            End If
        End Select
        Set lastShp = shp
    Next

    myRibbon.Invalidate

Cleanup:
    EndModifierKeySnapshot
    Exit Sub
Err_Handler:
    LogVbaError "ChangeValueBy", Err.Number, Err.Description
    EndModifierKeySnapshot
End Sub



' Liefert die Größe der Rundung eines abgerundeten Rechtecks in pt
' Prozent-Wert in den adjustments des shapes wird anhand der Recheckgröße umgerechnet
' Funktioniert auch für Pfeile (Fünfecke)
Private Function RoundedCornerSize(ByVal shp As Shape, Optional adj As Integer = 1) As Double
    Dim ref As Double

    On Error GoTo Err_Handler

    'Dim shp As Shape
    'Set shp = ActiveWindow.Selection.ShapeRange(1)

    If shp.Adjustments.Count < adj Then
        RoundedCornerSize = 0
        Exit Function
    End If

    ' Umrechnung Prozent zu Minimum aus Höhe und Breite bei bekannten Shape-Typen
    If adj = 1 Then
        Select Case shp.AutoShapeType
        Case msoShapePentagon, msoShapeChevron, msoShapeHexagon, msoShapeRoundedRectangle, msoShapeSnip1Rectangle, msoShapeSnip2DiagRectangle, msoShapeSnip2SameRectangle, msoShapeSnipRoundRectangle, msoShapeRound1Rectangle, msoShapeRound2DiagRectangle, msoShapeRound2SameRectangle
            ref = Min(shp.Height, shp.Width)
            ref = shp.Adjustments(1) * ref
            If ConvertPointsToCentimeters Then ref = Round(PointsToCentimeters(ref), 2)
            RoundedCornerSize = ref
        Case Else
            RoundedCornerSize = shp.Adjustments(1) * 100
        End Select
    Else
        RoundedCornerSize = shp.Adjustments(adj) * 100
    End If

Exit Function
Err_Handler:
End Function

' Ändert die Größe der Rundung eines abgerundeten Rechtecks
' Wert (in pt) wird anhand der Reckeckgröße auf Prozent-Wert in den adjustments des shapes umgerechnet
' Funktioniert auch für Pfeile (Fünfecke)
Public Function SetRoundedCornerSize(ByVal shp As Shape, ByVal newValue As Double, Optional adj As Integer = 1)
    Dim ref As Double

    On Error GoTo Err_Handler

    ' Umrechnung Prozent zu Minimum aus Höhe und Breite bei bekannten Shape-Typen
    If adj = 1 Then
        Select Case shp.AutoShapeType
        Case msoShapePentagon, msoShapeChevron, msoShapeHexagon, msoShapeRoundedRectangle, msoShapeSnip1Rectangle, msoShapeSnip2DiagRectangle, msoShapeSnip2SameRectangle, msoShapeSnipRoundRectangle, msoShapeRound1Rectangle, msoShapeRound2DiagRectangle, msoShapeRound2SameRectangle
            newValue = Max(0, newValue)
            ref = Min(shp.Height, shp.Width)
            If ConvertPointsToCentimeters Then newValue = CentimetersToPoints(newValue)
            shp.Adjustments(1) = newValue / ref
        Case Else
            shp.Adjustments(1) = newValue / 100
        End Select
    Else
        shp.Adjustments(adj) = newValue / 100
    End If

Exit Function
Err_Handler:
End Function

Private Function NormalizeShapePropertyControlId(ByVal controlID As String) As String
    If Left$(controlID, 3) = "inc" Or Left$(controlID, 3) = "dec" Or Left$(controlID, 3) = "res" Then
        NormalizeShapePropertyControlId = "eb" & Mid$(controlID, 4)
    Else
        NormalizeShapePropertyControlId = controlID
    End If
End Function

Private Function ParseShapePropertyInputValue(ByVal controlID As String, ByVal text As String) As Single
    controlID = NormalizeShapePropertyControlId(controlID)

    Select Case controlID
    Case "ebHSep", "ebVSep", "ebRectCorner", "ebParIndentFirst"
        ParseShapePropertyInputValue = CSng(text)
    Case Else
        ParseShapePropertyInputValue = Max(0, CSng(text))
    End Select
End Function

Private Function RequiresPointConversion(ByVal controlID As String) As Boolean
    controlID = NormalizeShapePropertyControlId(controlID)

    Select Case controlID
    Case "ebParPreSep", "ebParPostSep", "ebParWithin", "ebRotation", "ebLineWeight", "ebRectCorner"
        RequiresPointConversion = False
    Case Else
        RequiresPointConversion = ConvertPointsToCentimeters
    End Select
End Function

Private Function FormatShapePropertyValue(ByVal controlID As String, ByVal value As Single) As String
    controlID = NormalizeShapePropertyControlId(controlID)

    Select Case controlID
    Case "ebTranspFill", "ebTranspLine"
        FormatShapePropertyValue = Max(0, Round(value * 100))
    Case "ebLineWeight", "ebRectCorner"
        FormatShapePropertyValue = Max(0, Round(value, 2))
    Case "ebParPreSep", "ebParPostSep", "ebParWithin", "ebRotation"
        FormatShapePropertyValue = value
    Case Else
        If ConvertPointsToCentimeters Then
            FormatShapePropertyValue = Round(PointsToCentimeters(value), 2)
        Else
            FormatShapePropertyValue = value
        End If
    End Select
End Function

Private Function TryGetParagraphPropertyValue(ByVal shp As Shape, ByVal controlID As String, ByRef value As Single) As Boolean
    Dim txtRange As TextRange2

    On Error GoTo ErrHandler

    controlID = NormalizeShapePropertyControlId(controlID)
    Set txtRange = shp.TextFrame2.TextRange

    If txtRange.Paragraphs.Count > 0 Then
        Select Case controlID
        Case "ebParIndentFirst"
            value = txtRange.Paragraphs(1).ParagraphFormat.FirstLineIndent
        Case "ebParIndentLeft"
            value = txtRange.Paragraphs(1).ParagraphFormat.LeftIndent
        Case "ebParIndentRight"
            value = txtRange.Paragraphs(1).ParagraphFormat.RightIndent
        Case "ebParPreSep"
            value = txtRange.Paragraphs(1).ParagraphFormat.SpaceBefore
        Case "ebParPostSep"
            value = txtRange.Paragraphs(1).ParagraphFormat.SpaceAfter
        Case "ebParWithin"
            value = txtRange.Paragraphs(1).ParagraphFormat.SpaceWithin
        Case Else
            Exit Function
        End Select
    Else
        Select Case controlID
        Case "ebParIndentFirst"
            value = txtRange.ParagraphFormat.FirstLineIndent
        Case "ebParIndentLeft"
            value = txtRange.ParagraphFormat.LeftIndent
        Case "ebParIndentRight"
            value = txtRange.ParagraphFormat.RightIndent
        Case "ebParPreSep"
            value = txtRange.ParagraphFormat.SpaceBefore
        Case "ebParPostSep"
            value = txtRange.ParagraphFormat.SpaceAfter
        Case "ebParWithin"
            value = txtRange.ParagraphFormat.SpaceWithin
        Case Else
            Exit Function
        End Select
    End If

    TryGetParagraphPropertyValue = True
    Exit Function

ErrHandler:
End Function

Private Function TryGetShapePropertyValue(ByVal shp As Shape, ByVal controlID As String, ByRef value As Single) As Boolean
    On Error GoTo ErrHandler

    controlID = NormalizeShapePropertyControlId(controlID)

    Select Case controlID
    Case "ebMarginLeft"
        value = shp.TextFrame2.MarginLeft
    Case "ebMarginRight"
        value = shp.TextFrame2.MarginRight
    Case "ebMarginTop"
        value = shp.TextFrame2.MarginTop
    Case "ebMarginBottom"
        value = shp.TextFrame2.MarginBottom
    Case "ebPosLeft"
        value = GetLeft(shp)
    Case "ebPosTop"
        value = GetTop(shp)
    Case "ebPosRight"
        value = GetWidth(shp)
    Case "ebPosBottom"
        value = GetHeight(shp)
    Case "ebRotation"
        value = shp.Rotation
    Case "ebTranspFill"
        value = Max(0, shp.Fill.Transparency)
    Case "ebTranspLine"
        value = Max(0, shp.Line.Transparency)
    Case "ebLineWeight"
        value = Max(0, shp.Line.Weight)
    Case "ebRectCorner"
        If shp.Adjustments.Count < AdjustmentValue Then Exit Function
        value = RoundedCornerSize(shp, AdjustmentValue)
    Case Else
        TryGetShapePropertyValue = TryGetParagraphPropertyValue(shp, controlID, value)
        Exit Function
    End Select

    TryGetShapePropertyValue = True
    Exit Function

ErrHandler:
End Function

Private Function TrySetParagraphPropertyValue(ByVal shp As Shape, ByVal controlID As String, ByVal newValue As Single) As Boolean
    Dim txtRange As TextRange2

    On Error GoTo ErrHandler

    controlID = NormalizeShapePropertyControlId(controlID)
    Set txtRange = shp.TextFrame2.TextRange

    Select Case controlID
    Case "ebParIndentFirst"
        txtRange.ParagraphFormat.FirstLineIndent = newValue
    Case "ebParIndentLeft"
        txtRange.ParagraphFormat.LeftIndent = newValue
    Case "ebParIndentRight"
        txtRange.ParagraphFormat.RightIndent = newValue
    Case "ebParPreSep"
        txtRange.ParagraphFormat.SpaceBefore = newValue
    Case "ebParPostSep"
        txtRange.ParagraphFormat.SpaceAfter = newValue
    Case "ebParWithin"
        txtRange.ParagraphFormat.SpaceWithin = newValue
    Case Else
        Exit Function
    End Select

    TrySetParagraphPropertyValue = True
    Exit Function

ErrHandler:
End Function

Private Function TrySetShapePropertyValue(ByVal shp As Shape, ByVal controlID As String, ByVal newValue As Single) As Boolean
    On Error GoTo ErrHandler

    controlID = NormalizeShapePropertyControlId(controlID)

    If ShouldLinkTextMargins(controlID) Then
        shp.TextFrame2.MarginLeft = newValue
        shp.TextFrame2.MarginRight = newValue
        shp.TextFrame2.MarginTop = newValue
        shp.TextFrame2.MarginBottom = newValue
        TrySetShapePropertyValue = True
        Exit Function
    End If

    Select Case controlID
    Case "ebMarginLeft"
        shp.TextFrame2.MarginLeft = newValue
    Case "ebMarginRight"
        shp.TextFrame2.MarginRight = newValue
    Case "ebMarginTop"
        shp.TextFrame2.MarginTop = newValue
    Case "ebMarginBottom"
        shp.TextFrame2.MarginBottom = newValue
    Case "ebPosLeft"
        SetLeft shp, newValue
    Case "ebPosTop"
        SetTop shp, newValue
    Case "ebPosRight"
        SetWidth shp, newValue
    Case "ebPosBottom"
        SetHeight shp, newValue
    Case "ebRotation"
        shp.Rotation = newValue
    Case "ebTranspFill"
        shp.Fill.Transparency = Min(1, Max(0, newValue))
    Case "ebTranspLine"
        shp.Line.Transparency = Min(1, Max(0, newValue))
    Case "ebLineWeight"
        shp.Line.Weight = Max(0, newValue)
    Case "ebRectCorner"
        SetRoundedCornerSize shp, newValue, AdjustmentValue
    Case Else
        TrySetShapePropertyValue = TrySetParagraphPropertyValue(shp, controlID, newValue)
        Exit Function
    End Select

    TrySetShapePropertyValue = True
    Exit Function

ErrHandler:
End Function

Private Function TrySetShapeRangePropertyValue(ByVal shpRange As ShapeRange, ByVal controlID As String, ByVal newValue As Single) As Boolean
    On Error GoTo ErrHandler

    controlID = NormalizeShapePropertyControlId(controlID)

    If ShouldLinkTextMargins(controlID) Then
        shpRange.TextFrame2.MarginLeft = newValue
        shpRange.TextFrame2.MarginRight = newValue
        shpRange.TextFrame2.MarginTop = newValue
        shpRange.TextFrame2.MarginBottom = newValue
        TrySetShapeRangePropertyValue = True
        Exit Function
    End If

    Select Case controlID
    Case "ebMarginLeft"
        shpRange.TextFrame2.MarginLeft = newValue
    Case "ebMarginRight"
        shpRange.TextFrame2.MarginRight = newValue
    Case "ebMarginTop"
        shpRange.TextFrame2.MarginTop = newValue
    Case "ebMarginBottom"
        shpRange.TextFrame2.MarginBottom = newValue
    Case "ebPosLeft"
        shpRange.Left = newValue
    Case "ebPosTop"
        shpRange.Top = newValue
    Case "ebPosRight"
        shpRange.Width = newValue
    Case "ebPosBottom"
        shpRange.Height = newValue
    Case "ebRotation"
        shpRange.Rotation = newValue
    Case "ebTranspFill"
        shpRange.Fill.Transparency = Min(1, Max(0, newValue))
    Case "ebTranspLine"
        shpRange.Line.Transparency = Min(1, Max(0, newValue))
    Case "ebLineWeight"
        shpRange.Line.Weight = Max(0, newValue)
    Case Else
        Exit Function
    End Select

    TrySetShapeRangePropertyValue = True
    Exit Function

ErrHandler:
End Function

Function GetShapeSettingSingle(ByVal shp As Shape, controlID As String) As Single
    If Not TryGetShapePropertyValue(shp, controlID, GetShapeSettingSingle) Then
        Debug.Print controlID
    End If
End Function

Sub SetShapeSettingSingle(ByVal shp As Shape, controlID As String, ByVal newValue As Single)
    If Not TrySetShapePropertyValue(shp, controlID, newValue) Then
        Debug.Print controlID
    End If
End Sub

Private Function IsTextMarginControl(ByVal controlID As String) As Boolean
    controlID = NormalizeShapePropertyControlId(controlID)

    Select Case controlID
    Case "ebMarginLeft", "ebMarginRight", "ebMarginTop", "ebMarginBottom"
        IsTextMarginControl = True
    End Select
End Function

Private Function ShouldLinkTextMargins(ByVal controlID As String) As Boolean
    ShouldLinkTextMargins = LinkTextMargins And IsTextMarginControl(controlID)
End Function

Private Function ButtonActionUsesModifierKeys(ByVal controlID As String) As Boolean
    Select Case controlID
    Case "actSameHeight", "actSameHeight2", "actSameWidth", "actSameWidth2"
        ButtonActionUsesModifierKeys = True
    End Select
End Function


' Funktionen fuer Buttons
Sub btnAction(control As IRibbonControl)
    Dim oAgenda As ToolboxAgenda
    Dim hasModifierSnapshot As Boolean

    On Error GoTo Err_Handler
    hasModifierSnapshot = ButtonActionUsesModifierKeys(control.Id)
    If hasModifierSnapshot Then BeginModifierKeySnapshot
    Select Case control.Id
    ' Objekte auswaehlen
    Case "actSelectByShape"
        SelectShapesByShapeType
    Case "actSelectByLine"
        SelectShapesByLineType
    Case "actSelectByFill"
        SelectShapesByFillType

    ' Objekthoehe/-breite angleichen
    Case "actSameHeight", "actSameHeight2"
        If IsShiftKeyDown Then
            SetSameHeight "Min"
        Else
            SetSameHeight
        End If
    Case "actSameHeightMin"
        SetSameHeight "Min"
    Case "actSameHeightMean"
        SetSameHeight "Mean"
    Case "actSameHeightLast"
        SetSameHeight "Last"

    Case "actSameWidth", "actSameWidth2"
        If IsShiftKeyDown Then
            SetSameWidth "Min"
        Else
            SetSameWidth
        End If
    Case "actSameWidthMin"
        SetSameWidth "Min"
    Case "actSameWidthMean"
        SetSameWidth "Mean"
    Case "actSameWidthLast"
        SetSameWidth "Last"

    Case "actSwap", "actSwap2"
        SwapPosition
    Case "actSwapSize"
        SwapPositionSize
    Case "actReplaceKeepSize"
        ReplaceKeepSize

    ' Horizontaler/Vertikaler Verbinder
    Case "actHConnect"
        AddConnectorShapeLeftRight
    Case "actVConnect"
        AddConnectorShapeTopBottom

    ' Texte auf/in Shapes
    Case "actTextIntoShape"
        MoveTextIntoShape
    Case "actTextOutOfShape"
        MoveTextOutOfShapes
    Case "actAddProtectedHyphen"
        AddProtectedHyphen
    Case "actAddProtectedSpace"
        AddProtectedSpace
    Case "actAddProtectedNarrowSpace"
        AddProtectedNarrowSpace

    ' Texte ersetzen/löschen
    Case "actShapeTextReplace"
        ReplaceAllText
    Case "actShapeTextRemove"
        RemoveAllText

    ' Einfügen
'    Case "actPasteAsPicturePng"
'        PasteAsPicturePng
    Case "actPasteToSlides"
        PasteOnSlides
    Case "actPasteAndReplace"
        PasteAndReplace

    ' Aufräumen
    Case "actCleanAuthor"
        CleanAuthor
    Case "actCleanUnusedDesigns"
        CleanUnusedDesigns
    Case "actCleanSlideMasters"
        CleanSlideMasters

    ' Shapes ein/ausblende
    Case "actShapesHide"
        HideShapes
    Case "actShapesShow"
        ShowShapes

    ' Objekte zerlegen/zusammenführen
    Case "actSplitShapeByParagraphs"
        SplitShapeByParagraphs
    Case "actJoinShapesWithText"
        JoinShapesWithText

    'Sticker
    Case "actSticker"
        AddSticker
    Case "actStickerTopCenter"
        AddSticker "top-center"

    'Process
    Case "actProcessAdd"
        AddProcessShapes

    ' Slides / Templates
    Case "actSlideNumbering"
        ToggleSlideNumbering
    Case "actTemplateSlide"
        ShowTemplateDialog
    Case "actThemeApply"
        ApplyThemeFromFile

    ' Agenda
    Case "actCreateAgendaTextBox"
        Set oAgenda = New ToolboxAgenda
        oAgenda.CreateAgendaTextBoxOnSlide ActiveWindow.View.Slide
    Case "actCreateAgendaFromSlide"
        Set oAgenda = New ToolboxAgenda
        oAgenda.CreateFromCurrentSlide
    Case "actUpdateAgenda"
        Set oAgenda = New ToolboxAgenda
        oAgenda.CreateOrUpdateAgenda
    Case "actRemoveAgenda"
        Set oAgenda = New ToolboxAgenda
        oAgenda.RemoveAgenda

    ' Sprache
    Case "actLangDe", "actLangDe2"
        setLanguage msoLanguageIDGerman
    Case "actLangEnUs", "actLangEnUs2"
        setLanguage msoLanguageIDEnglishUS
    Case "actLangEnUk", "actLangEnUk2"
        setLanguage msoLanguageIDEnglishUK

    ' Slide-Selection
    Case "btnSendSelectionAsAttachment"
        SendEmailFromSlideSelection
    Case "btnSelectedSlidesSaveAs"
        CreatePresentationFromSlideSelection

    ' Text
    Case "textMarginZero"
        TextMarginZero

    ' Multiply Split
    Case "actSplitHorizontal"
        SplitShapes SplitRowsCols, SplitSep
    Case "actSplitVertical"
        SplitShapes SplitRowsCols, SplitSep, True
    Case "actMultiplyHorizontal"
        MultiplyShapes SplitRowsCols, SplitSep
    Case "actMultiplyVertical"
        MultiplyShapes SplitRowsCols, SplitSep, True

    ' Arrange
    Case "actArrangeTop"
        ArrangeByLast 1
    Case "actArrangeBottom"
        ArrangeByLast 2
    Case "actArrangeLeft"
        ArrangeByLast 3
    Case "actArrangeRight"
        ArrangeByLast 4
    Case "actArrangeVMiddle"
        ArrangeByLast 5
    Case "actArrangeMiddle"
        ArrangeByLast 6
    Case "actStretchLeft"
        StretchByLast 1
    Case "actStretchRight"
        StretchByLast 2
    Case "actStretchTop"
        StretchByLast 3
    Case "actStretchBottom"
        StretchByLast 4
    Case "actPickupShapeBounds"
        PickUpShapeBounds
    Case "actApplyShapePosition"
        ApplyPickedShapePosition
    Case "actApplyShapeSize"
        ApplyPickedShapeSize

    ' Info
    Case "lblxInfo", "lblxInfo2"
        If MsgBox("BKT Legacy Toolbox v" & BKT_LEGACY_VERSION & vbCrLf & vbCrLf & "Website jetzt ˆffnen?", vbYesNo + vbQuestion, "BKT Legacy Toolbox") = vbYes Then
            OpenUrl "https://www.bkt-toolbox.de/legacy"
        End If
    Case "lblxWebsite"
        OpenUrl "https://www.bkt-toolbox.de/legacy"

    End Select

    myRibbon.Invalidate

Cleanup:
    If hasModifierSnapshot Then EndModifierKeySnapshot
    Exit Sub
Err_Handler:
    If hasModifierSnapshot Then EndModifierKeySnapshot
End Sub

Sub galAction(control As IRibbonControl, selectedID As String, selectedIndex As Integer)

    On Error GoTo Err_Handler
    Select Case control.Id
      Case "galFillTransparency"
        SetFillTransparency selectedIndex / 10
      Case "galLineTransparency"
        SetLineTransparency selectedIndex / 10
    End Select

Exit Sub
Err_Handler:
End Sub


Sub GetThinkCellMenuContent(control As IRibbonControl, ByRef xmlStr)
'    Dim i As Integer
'
'    Debug.Print ActiveWindow.Panes.Count
'
'    For i = 1 To Application.CommandBars.Count
'        Debug.Print Application.CommandBars(i).Name
'    Next
'    Debug.Assert False


'    xmlStr = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" xmlns:tc=""thinkcell.addin"">" & vbNewLine & _
'             "<button idQ=""tc:btnPastePlainText"" />" & vbNewLine & _
'             "<gallery idQ=""tc:galCharts"" />" & vbNewLine & _
'             "<control idQ=""tc:menuBasic"" />" & vbNewLine & _
'             "<button idQ=""tc:btnSaveSlides"" label=""x"" />" & vbNewLine & _
'             "<control idQ=""tc:btnSendSlides"" />" & vbNewLine & _
'             "<control idQ=""tc:btnSameWidth"" />" & vbNewLine & _
'             "<control idQ=""tc:btnSameHeight"" />" & vbNewLine & _
'             "<button id=""xxbutton1"" label=""Button 1"" />" & vbNewLine & _
'             "</menu>"

'    xmlStr = "<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">" & vbNewLine & _
'             "<button id=""xxbutton2"" label=""Button 2"" />" & vbNewLine & _
'             "<button id=""xxbutton3"" label=""Button 3"" />" & vbNewLine & _
'             "</menu>"
End Sub
