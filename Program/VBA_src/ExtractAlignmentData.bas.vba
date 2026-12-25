'Extract data from AutoCAD element
'This Macro is desinged for extracting data form Autocad elements.
'Today is June 4, 2004. The protype will only concentrate on Tangent and Curve elements.
'Spiral element is also supported. Added on June 7, 2004.

Sub ExtractALD()
    Dim StartPoint As Variant
    Dim EndPoint As Variant
    Dim NormalPoint As Variant
    Dim EleAngle1 As Variant
    Dim EleAngle2 As Variant
    Dim EleLength As Variant
    Dim EleRadius As Variant
    Dim xdataType As Variant
    Dim xdataValue As Variant
    Dim appName As String
    
    Dim Ha(0 To 20000) As AlignmentData
    Dim ed(0 To 20000) As ElementData
    
    appName = "TRACK"
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    
'On Error GoTo continue
'    ThisDrawing.SelectionSets("Curves").Delete
'continue:
    For Each ss In ThisDrawing.SelectionSets  'remove the duplicated ss "curves"
        If ss.name = "Curves" Then
            ss.Delete
            Exit For
        End If
    Next
    Set sset = ThisDrawing.SelectionSets.Add("Curves")
    ThisDrawing.Utility.Prompt (Chr(13) & AL_T("prm.selectTheFirstObjectThen"))
    sset.SelectOnScreen
    
EleIndex = 0
For Each element In sset
Select Case (element.EntityName)
Case "AcDbPolyline"
'    ThisDrawing.Utility.Prompt (Chr(13) & "AcDbPolyline unsupported, please explode it.")
    element.GetXData appName, xdataType, xdataValue
    retCoord = element.Coordinates
    b = LBound(retCoord)
    t = UBound(retCoord)
    
    ed(EleIndex).TSC = "S"
    ed(EleIndex).EndNE.Easting = Format(retCoord(t - 1), "0.000000000")
    ed(EleIndex).EndNE.Northing = Format(retCoord(t), "0.000000000")
    ed(EleIndex).StartNE.Easting = Format(retCoord(b), "0.000000000")
    ed(EleIndex).StartNE.Northing = Format(retCoord(b + 1), "0.000000000")
    ed(EleIndex).RadiusCurveType = "SPIRAL"
    
    If IsEmpty(xdataValue) Then
        ed(EleIndex).StartAzimuth = "N/A"
        ed(EleIndex).EndAzimuth = "N/A"
        ed(EleIndex).length = Format(element.length, "0.00000")
    Else
        ed(EleIndex).StartAzimuth = dms(xdataValue(3))
        ed(EleIndex).EndAzimuth = dms(xdataValue(4))
        ed(EleIndex).length = Format(xdataValue(5), "0.00000")
    End If
    
    EleIndex = EleIndex + 1
Case "AcDb2dPolyline"
    element.GetXData appName, xdataType, xdataValue
    retCoord = element.Coordinates
    b = LBound(retCoord)
    t = UBound(retCoord)
    
    ed(EleIndex).TSC = "S"
    ed(EleIndex).EndNE.Easting = Format(retCoord(t - 2), "0.000000000")
    ed(EleIndex).EndNE.Northing = Format(retCoord(t - 1), "0.000000000")
    ed(EleIndex).StartNE.Easting = Format(retCoord(b), "0.000000000")
    ed(EleIndex).StartNE.Northing = Format(retCoord(b + 1), "0.000000000")
    ed(EleIndex).RadiusCurveType = "SPIRAL"
    
    If IsEmpty(xdataValue) Then
        ed(EleIndex).StartAzimuth = "N/A"
        ed(EleIndex).EndAzimuth = "N/A"
        ed(EleIndex).length = Format(element.length, "0.00000")
    Else
        ed(EleIndex).StartAzimuth = dms(xdataValue(3))
        ed(EleIndex).EndAzimuth = dms(xdataValue(4))
        ed(EleIndex).length = Format(xdataValue(5), "0.00000")
    End If
    
    EleIndex = EleIndex + 1
Case "AcDbLine"
    StartPoint = element.StartPoint
    EndPoint = element.EndPoint
    EleAngle1 = element.Angle
    EleLength = element.length
    
    ed(EleIndex).TSC = "T"
    ed(EleIndex).StartAzimuth = dms(amz(WorksheetFunction.Degrees(EleAngle1)))
    ed(EleIndex).EndAzimuth = dms(amz(WorksheetFunction.Degrees(EleAngle1)))
    ed(EleIndex).EndNE.Easting = Format(EndPoint(0), "0.000000000")
    ed(EleIndex).EndNE.Northing = Format(EndPoint(1), "0.000000000")
    ed(EleIndex).StartNE.Easting = Format(StartPoint(0), "0.000000000")
    ed(EleIndex).StartNE.Northing = Format(StartPoint(1), "0.000000000")
    ed(EleIndex).length = Format(EleLength, "0.00000")
    ed(EleIndex).RadiusCurveType = "STRAIGHT"
    
    EleIndex = EleIndex + 1
Case "AcDbArc"
    StartPoint = element.StartPoint
    EndPoint = element.EndPoint
    EleAngle1 = element.startAngle
    EleAngle2 = element.endAngle
    EleLength = element.ArcLength
    EleRadius = element.Radius
    NormalPoint = element.normal
    
    'Curve normal Z=1 or -1
    If NormalPoint(2) = 1 Then
        ed(EleIndex).StartAzimuth = dms(amz(WorksheetFunction.Degrees(EleAngle1) + 90))
        ed(EleIndex).EndAzimuth = dms(amz(WorksheetFunction.Degrees(EleAngle2) + 90))
    Else
        ed(EleIndex).StartAzimuth = dms(WorksheetFunction.Degrees(EleAngle1))
        ed(EleIndex).EndAzimuth = dms(WorksheetFunction.Degrees(EleAngle2))
    End If
    ed(EleIndex).TSC = "C"
    ed(EleIndex).EndNE.Easting = Format(EndPoint(0), "0.000000000")
    ed(EleIndex).EndNE.Northing = Format(EndPoint(1), "0.000000000")
    ed(EleIndex).StartNE.Easting = Format(StartPoint(0), "0.000000000")
    ed(EleIndex).StartNE.Northing = Format(StartPoint(1), "0.000000000")
    ed(EleIndex).length = Format(EleLength, "0.00000")
    ed(EleIndex).RadiusCurveType = Format(EleRadius, "0.00000")
    
    
    EleIndex = EleIndex + 1
Case Else
End Select
Next

    sset.Delete
    
'Find the beginning point of a alignment
bFind = False
        For a = 1 To EleIndex - 1 Step 1
            If rtopr(ed(0).EndNE.Easting - ed(a).EndNE.Easting, ed(0).EndNE.Northing - ed(a).EndNE.Northing) < 0.001 _
            Or rtopr(ed(0).EndNE.Easting - ed(a).StartNE.Easting, ed(0).EndNE.Northing - ed(a).StartNE.Northing) < 0.001 Then
                bFind = True
                Exit For
            End If
        Next
        
    If Not bFind Then
        temp = ed(0).EndNE.Easting
        ed(0).EndNE.Easting = ed(0).StartNE.Easting
        ed(0).StartNE.Easting = temp
        
        temp = ed(0).EndNE.Northing
        ed(0).EndNE.Northing = ed(0).StartNE.Northing
        ed(0).StartNE.Northing = temp
        
        temp = dms(normal(caldms(ed(0).StartAzimuth) + 180))
        ed(0).StartAzimuth = dms(normal(caldms(ed(0).EndAzimuth) + 180))
        ed(0).EndAzimuth = temp
    End If
    
'Open "d:\temp\curvedata.txt" For Random As #1 Len = Len(ED(0))
'For a = 0 To EleIndex - 1 Step 1
'    Put #1, , ED(a)
'Next
'Close #1
        Ha(0).TSC = "T" + ed(0).TSC
        Ha(0).Azimuth = ed(0).StartAzimuth
        Ha(0).Chainage = "0.00000"
        Ha(0).length = ed(0).length
        Ha(0).NE.Easting = ed(0).StartNE.Easting
        Ha(0).NE.Northing = ed(0).StartNE.Northing
        Ha(0).RadiusCurveType = ed(0).RadiusCurveType
        Ha(1).NE.Easting = ed(0).EndNE.Easting
        Ha(1).NE.Northing = ed(0).EndNE.Northing
        Ha(1).Azimuth = ed(0).EndAzimuth

        For a = 1 To EleIndex - 1 Step 1
        For b = 1 To EleIndex - 1 Step 1
            If rtopr(Val(Ha(a).NE.Easting) - Val(ed(b).StartNE.Easting), Val(Ha(a).NE.Northing) - Val(ed(b).StartNE.Northing)) < 0.001 Then
                Ha(a).TSC = Mid(Ha(a - 1).TSC, 2, 1) + ed(b).TSC
                If Trim(ed(b).StartAzimuth) = "N/A" Then
                Else
                Ha(a).Azimuth = ed(b).StartAzimuth
                End If
                Ha(a).Chainage = Format(Val(Ha(a - 1).Chainage) + Val(Ha(a - 1).length), "0.00000")
                Ha(a).length = ed(b).length
                Ha(a).NE.Easting = ed(b).StartNE.Easting
                Ha(a).NE.Northing = ed(b).StartNE.Northing
                Ha(a).RadiusCurveType = ed(b).RadiusCurveType
                Ha(a + 1).NE.Easting = ed(b).EndNE.Easting
                Ha(a + 1).NE.Northing = ed(b).EndNE.Northing
                Ha(a + 1).TSC = ed(b).TSC + "T"
                Ha(a + 1).Chainage = Format(Val(Ha(a).Chainage) + Val(ed(b).length), "0.00000")
                If Trim(ed(b).EndAzimuth) = "N/A" Then
                Else
                Ha(a + 1).Azimuth = ed(b).EndAzimuth
                End If
                ed(b).StartNE.Easting = "SORBED"
                ed(b).StartNE.Northing = "SORBED"
                ed(b).EndNE.Easting = "SORBED"
                ed(b).EndNE.Northing = "SORBED"
           Exit For
            End If
            If rtopr(Val(Ha(a).NE.Easting) - Val(ed(b).EndNE.Easting), Val(Ha(a).NE.Northing) - Val(ed(b).EndNE.Northing)) < 0.001 Then
                Ha(a).TSC = Mid(Ha(a - 1).TSC, 2, 1) + ed(b).TSC
                If Trim(ed(b).EndAzimuth) = "N/A" Then
                Else
                Ha(a + 1).Azimuth = dms(normal(caldms(ed(b).StartAzimuth) + 180))
                End If
                Ha(a).Chainage = Format(Val(Ha(a - 1).Chainage) + Val(Ha(a - 1).length), "0.00000")
                Ha(a).length = ed(b).length
                Ha(a + 1).NE.Easting = ed(b).StartNE.Easting
                Ha(a + 1).NE.Northing = ed(b).StartNE.Northing
                Ha(a).RadiusCurveType = ed(b).RadiusCurveType
                Ha(a).NE.Easting = ed(b).EndNE.Easting
                Ha(a).NE.Northing = ed(b).EndNE.Northing
                Ha(a + 1).TSC = ed(b).TSC + "T"
                Ha(a + 1).Chainage = Format(Val(Ha(a).Chainage) + Val(ed(b).length), "0.00000")
                If Trim(ed(b).StartAzimuth) = "N/A" Then
                Else
                Ha(a).Azimuth = dms(normal(caldms(ed(b).EndAzimuth) + 180))
                End If
                ed(b).StartNE.Easting = "SORBED"
                ed(b).StartNE.Northing = "SORBED"
                ed(b).EndNE.Easting = "SORBED"
                ed(b).EndNE.Northing = "SORBED"
            Exit For
            End If
        Next
        Next
        
   Dim fso
   Set fso = CreateObject("Scripting.FileSystemObject")
   
Reenter:

saveasfilename = InputBox(AL_T("msg.fileName4CharactersMax"))
    PrjName = GetSetting(appName:="AlignmentTools", Section:="PrjName", _
                           key:="PrjName", Default:="other")

   If (fso.FileExists(ProgramPath + "\AlignmentTools\DataTable\" + PrjName + "\" + saveasfilename + "H.ALD")) Then
      RetVal = MsgBox(PrjName + "\" + saveasfilename + "H.ALD" + " exists. Overwrite?", vbOKCancel)
      If RetVal = vbOK Then
    Kill AL_ANSIPath(ProgramPath + "\AlignmentTools\DataTable\" + PrjName + "\" + saveasfilename + "H.ALD")
    Else
    GoTo Reenter
    End If
   End If



Open AL_ANSIPath(ProgramPath + "\AlignmentTools\DataTable\" + PrjName + "\" + saveasfilename + "H.ALD") For Random As #1 Len = Len(Ha(0))
For a = 0 To EleIndex Step 1
    Put #1, , Ha(a)
Next
Close #1
End Sub
