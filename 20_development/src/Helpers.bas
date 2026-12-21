Attribute VB_Name = "Helpers"
Option Explicit

Public ScaleFrom As MsoScaleFrom
Public Const BKT_LEGACY_VERSION As String = "1.7.0"
Private Const BKT_SETTINGS_APP_NAME As String = "BKT-Legacy"
Public ErrorLoggingEnabled As Boolean

Public Function GetBktSetting(ByVal section As String, ByVal key As String, Optional ByVal defaultValue As String = "") As String
    On Error GoTo ErrHandler
    GetBktSetting = GetSetting(BKT_SETTINGS_APP_NAME, section, key, defaultValue)
    'Debug.Print "restored=[" & GetSetting(BKT_SETTINGS_APP_NAME, section, key, "<missing>") & "]"
    Exit Function
ErrHandler:
    GetBktSetting = defaultValue
    'Debug.Print "setting error, fallback to default"
End Function

Public Function SaveBktSetting(ByVal section As String, ByVal key As String, ByVal value As String) As Boolean
    On Error GoTo ErrHandler
    SaveSetting BKT_SETTINGS_APP_NAME, section, key, value
    SaveBktSetting = True
    'Debug.Print "stored=[" & GetSetting(BKT_SETTINGS_APP_NAME, section, key, "<missing>") & "]"
    Exit Function
ErrHandler:
    'Debug.Print "setting cannot be saved"
End Function

Public Function GetVbaErrorLogPath() As String
    Dim logFolder As String

    On Error Resume Next
#If Mac Then
    logFolder = Environ$("TMPDIR")
#Else
    logFolder = Environ$("TEMP")
#End If
    If Len(logFolder) = 0 Then logFolder = Environ$("TMP")
    If Len(logFolder) = 0 Then Exit Function
    Do While Right$(logFolder, 1) = "/" Or Right$(logFolder, 1) = "\"
        logFolder = Left$(logFolder, Len(logFolder) - 1)
    Loop

#If Mac Then
    GetVbaErrorLogPath = logFolder & "/BKT-Legacy-errors.log"
#Else
    GetVbaErrorLogPath = logFolder & "\BKT-Legacy-errors.log"
#End If
End Function

Public Function LogVbaError(ByVal source As String, ByVal errorNumber As Long, ByVal errorDescription As String) As Boolean
    Dim logPath As String
    Dim fileNumber As Integer
    Dim fileIsOpen As Boolean

    If Not ErrorLoggingEnabled Then Exit Function

    On Error GoTo ErrHandler
    logPath = GetVbaErrorLogPath()
    If Len(logPath) = 0 Then Exit Function

    fileNumber = FreeFile
    Open logPath For Append As #fileNumber
    fileIsOpen = True
    Print #fileNumber, Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbTab & source & vbTab & CStr(errorNumber) & vbTab & Replace(Replace(Replace(errorDescription, vbCr, " "), vbLf, " "), vbTab, " ")
    Close #fileNumber
    fileIsOpen = False
    LogVbaError = True
    Exit Function

ErrHandler:
    On Error Resume Next
    If fileIsOpen Then Close #fileNumber
End Function

Public Sub OpenUrl(ByVal url As String)
    Dim normalizedUrl As String

    normalizedUrl = Trim$(url)
    If Len(normalizedUrl) = 0 Then Exit Sub

    On Error GoTo ErrHandler
    ActivePresentation.FollowHyperlink Address:=normalizedUrl, NewWindow:=True
    Exit Sub

ErrHandler:
    MsgBox "Could not open webpage:" & vbCrLf & normalizedUrl, vbExclamation
End Sub


Public Function PointsToCentimeters(ByVal pt As Double) As Double
    PointsToCentimeters = pt * 2.54 / 72
End Function

Public Function CentimetersToPoints(ByVal cm As Double) As Double
    CentimetersToPoints = cm * 72 / 2.54
End Function


Public Function ParagraphHeight(ByVal par As TextRange, Optional ByVal withParSpaces As Boolean = True) As Single
    Dim parHeight As Single

    ' Absatzhoehe bestimmen
    With par
        parHeight = .Lines.Count * LineHeight(par)
        If withParSpaces Then
            parHeight = parHeight + Max(0, .ParagraphFormat.SpaceBefore) + Max(0, .ParagraphFormat.SpaceAfter)
        End If
    End With

    ParagraphHeight = parHeight
End Function

Public Function LineHeight(ByVal par As TextRange) As Single
    With par
        If .ParagraphFormat.LineRuleWithin Then
            ' spacing = number of lines
            ' Annahme zur Korrektur der Abst?nde: Abstand zwischen zwei Zeilen ist 0.2pt
            LineHeight = .Font.Size * (Max(0, .ParagraphFormat.SpaceWithin) + 0.2)
        Else
            ' spacing = number of pt
            ' Annahme zur Korrektur der Abst?nde: Abstand zwischen zwei Zeilen ist 0.2pt
            LineHeight = .ParagraphFormat.SpaceWithin '+ 0.1 * .Font.Size
        End If
    End With

End Function



' CR und LF Zeichen am Ende eines Absatzes entfernen
Public Sub TrimNewLineCharacters(ByVal par As TextRange)
    Dim charCode As Long
    Dim deleteChar As Boolean

    Do
        charCode = Asc(par.Characters(par.Length, 1))
        deleteChar = (charCode = 10 Or charCode = 13)
        If deleteChar Then
            par.Characters(par.Length, 1).Delete
        End If
    Loop Until deleteChar = False
End Sub


' CR und LF Zeichen am Ende eines Strings entfernen
Public Function TrimParagraphText(ByVal text As String) As String
    Dim charCode As Long
    Dim deleteChar As Boolean

    If Len(text) = 0 Then Exit Function

    Do
        charCode = Asc(Right(text, 1))
        deleteChar = (charCode = 10 Or charCode = 13)
        If deleteChar Then
            text = Left(text, Len(text) - 1)
        End If
    Loop Until deleteChar = False Or Len(text) = 0

    TrimParagraphText = text
End Function



Public Sub DeleteUnselectedSlides(ByRef newPres As Presentation, ByRef selectedSlideRange As SlideRange)
    Dim sld As Slide
    Dim sldIndex As Long
    Dim deleteSlide As Boolean

    ' Folien entfernen, die nicht ausgew?hlt waren
    ' Folien rueckwaerts durchgehen und schauen, ob Index in Range dabei ist
    For sldIndex = newPres.Slides.Count To 1 Step -1
        deleteSlide = True
        For Each sld In selectedSlideRange
            If sld.SlideIndex = sldIndex Then
                deleteSlide = False
                Exit For
            End If
        Next
        If deleteSlide Then newPres.Slides(sldIndex).Delete
    Next
End Sub

' Public Function GetSelectionShapeRange(ByRef sel As Selection) As ShapeRange
'     If sel Is Nothing Then Exit Function
'     If sel.HasChildShapeRange Then
'         Set GetSelectionShapeRange = sel.ChildShapeRange
'     ElseIf sel.Type = ppSelectionShapes Or sel.Type = ppSelectionText Then
'         Set GetSelectionShapeRange = sel.ShapeRange
'     End If
' End Function


' Funktionen f?r top, left, width, height unter Ber?cksichtigung der ScaleFrom-Einstellung

Public Function GetLeft(ByRef shp As Shape) As Single
    Dim pin_add As Single
    pin_add = 0
    If ScaleFrom = msoScaleFromMiddle Then
        pin_add = 0.5 * shp.Width
    ElseIf ScaleFrom = msoScaleFromBottomRight Then
        pin_add = shp.Width
    End If

    GetLeft = shp.Left + pin_add
End Function

Public Sub SetLeft(ByRef shp As Shape, ByVal lft As Single)
    shp.IncrementLeft lft - GetLeft(shp)
End Sub

Public Function GetTop(ByRef shp As Shape) As Single
    Dim pin_add As Single
    pin_add = 0
    If ScaleFrom = msoScaleFromMiddle Then
        pin_add = 0.5 * shp.Height
    ElseIf ScaleFrom = msoScaleFromBottomRight Then
        pin_add = shp.Height
    End If
    GetTop = shp.Top + pin_add
End Function

Public Sub SetTop(ByRef shp As Shape, ByVal tp As Single)
    shp.IncrementTop tp - GetTop(shp)
End Sub

Public Function GetWidth(ByRef shp As Shape) As Single
    GetWidth = shp.Width
End Function

Public Sub SetWidth(ByRef shp As Shape, ByVal wdth As Single)
    Dim factor As Single
    On Error GoTo ErrFallback
    'workaround for zero width
    If shp.Width = 0 Then
        shp.Width = 1
    End If
    factor = wdth / shp.Width
    shp.ScaleWidth factor, msoFalse, ScaleFrom
Exit Sub

ErrFallback:
    shp.Width = wdth
End Sub

Public Function GetHeight(ByRef shp As Shape) As Single
    GetHeight = shp.Height
End Function

Public Sub SetHeight(ByRef shp As Shape, ByVal hght As Single)
    Dim factor As Single
    On Error GoTo ErrFallback
    'workaround for zero height
    If shp.Height = 0 Then
        shp.Height = 1
    End If
    factor = hght / shp.Height
    shp.ScaleHeight factor, msoFalse, ScaleFrom
Exit Sub

ErrFallback:
    shp.Height = hght
End Sub
