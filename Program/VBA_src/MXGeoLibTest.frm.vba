Private Sub CommandButton1_Click()
For Each elem In ThisDrawing.ModelSpace
    ThisDrawing.Utility.Prompt elem.EntityName + Chr(13) + Chr(10)
Next
End Sub

Private Sub CommandButton2_Click()
    Me.Hide
    Dim Ha(0 To 500) As AlignmentData
    Dim Object As Object
    Dim retPt As Variant
    Dim PickedPoint As Variant, TransMatrix As Variant, ContextData As Variant
    
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\DataTable\x99uH.ALD") For Random As #1 Len = Len(Ha(0))
    
    ThisDrawing.Utility.GetSubEntity Object, PickedPoint, TransMatrix, ContextData
    TSCtext = "T"
    Select Case Object.EntityName
    Case "MXACString"
        For a = 1 To Object.HorizAlignInfo.Count
            Select Case (Object.HorizAlignInfo.Item(a).ElementType)
            Case eHorizTangent
                Ha(a - 1).Chainage = Format(Object.HorizAlignInfo.Item(a).StartStation, "0.00000")
                Ha(a - 1).Azimuth = dms(WorksheetFunction.Degrees(Object.HorizAlignInfo.Item(a).Bearing))
                Ha(a - 1).length = Format(Object.HorizAlignInfo.Item(a).length, "0.00000")
                retPt = Object.HorizAlignInfo.Item(a).StartPoint
                Ha(a - 1).NE.Easting = Format(retPt(0), "0.00000")
                Ha(a - 1).NE.Northing = Format(retPt(1), "0.00000")
                Ha(a - 1).RadiusCurveType = "STRAIGHT"
                Ha(a - 1).TSC = TSCtext + "T"
                TSCtext = "T"
            Case eHorizClothoid
                Ha(a - 1).Chainage = Format(Object.HorizAlignInfo.Item(a).StartStation, "0.00000")
                Ha(a - 1).Azimuth = dms(WorksheetFunction.Degrees(Object.HorizAlignInfo.Item(a).StartBearing))
                Ha(a - 1).length = Format(Object.HorizAlignInfo.Item(a).length, "0.00000")
                retPt = Object.HorizAlignInfo.Item(a).StartPoint
                Ha(a - 1).NE.Easting = Format(retPt(0), "0.00000")
                Ha(a - 1).NE.Northing = Format(retPt(1), "0.00000")
                Select Case (Object.HorizAlignInfo.Item(a).Type)
                Case Clothoid
                    Ha(a - 1).RadiusCurveType = "SPIRAL"
                Case Cosine
                    Ha(a - 1).RadiusCurveType = "HALFSINE"
                Case Else
                End Select
                Ha(a - 1).TSC = TSCtext + "S"
                TSCtext = "S"
            Case eHorizArc
                Ha(a - 1).Chainage = Format(Object.HorizAlignInfo.Item(a).StartStation, "0.00000")
                Ha(a - 1).Azimuth = dms(WorksheetFunction.Degrees(Object.HorizAlignInfo.Item(a).StartBearing))
                Ha(a - 1).length = Format(Object.HorizAlignInfo.Item(a).length, "0.00000")
                retPt = Object.HorizAlignInfo.Item(a).StartPoint
                Ha(a - 1).NE.Easting = Format(retPt(0), "0.00000")
                Ha(a - 1).NE.Northing = Format(retPt(1), "0.00000")
                Ha(a - 1).RadiusCurveType = Format(Abs(Object.HorizAlignInfo.Item(a).Radius), "0.00000")
                Ha(a - 1).TSC = TSCtext + "C"
                TSCtext = "C"
            Case Else
            End Select
            Put #1, , Ha(a - 1)
        Next
                a = a - 1
                Ha(a).Chainage = Format(Object.HorizAlignInfo.Item(a).EndStation, "0.00000")
                If Object.HorizAlignInfo.Item(a).ElementType = eHorizTangent Then
                    Ha(a).Azimuth = dms(WorksheetFunction.Degrees(Object.HorizAlignInfo.Item(a).Bearing))
                Else
                    Ha(a).Azimuth = dms(WorksheetFunction.Degrees(Object.HorizAlignInfo.Item(a).EndBearing))
                End If
                retPt = Object.HorizAlignInfo.Item(a).EndPoint
                Ha(a).NE.Easting = Format(retPt(0), "0.00000")
                Ha(a).NE.Northing = Format(retPt(1), "0.00000")
                Ha(a).TSC = TSCtext + "T"
                Put #1, , Ha(a)
        
    Case Else
    End Select
    Close #1
    Me.show
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
End Sub
