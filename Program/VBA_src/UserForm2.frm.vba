Private Type VerticalAlignment
    Plat As String * 3
    UpDown As String * 1
    Chainage As String * 15
    Elevation As String * 10
    Grade As String * 10
    KValue As String * 15
    eli As String * 10
    LVC As String * 10
    mo As String * 10
End Type

Private Type Coordinates
    Easting As String * 12
    Northing As String * 13
End Type

Private Type AlignmentData
    Plat As String * 3
    UpDown As String * 1
    TSC As String * 2
    NE As Coordinates
    Chainage As String * 15
    Azimuth As String * 13
    length As String * 15
    RadiusCurveType As String * 8
    CircularCurveNo As String * 9
End Type

Dim Ha(0 To 500) As AlignmentData

Dim VA(700) As VerticalAlignment
Dim VAC(700) As VerticalAlignment
Dim mypath As String
Dim CurrentIndex As Integer
Dim index As Integer
Dim HaIndex As Integer


Private Sub ComboBox1_Change()
    TextBox1.Text = ""
        Open AL_ANSIPath(mypath + ComboBox1.Value) For Random As #1 Len = Len(VA(0))
        index = 0
        Do
            Get #1, , VA(index)
            TextBox1.Text = TextBox1.Text + VA(index).Chainage + Chr(13)
            index = index + 1
        Loop Until EOF(1)
        Close #1
End Sub

Private Sub ComboBox2_Change()
    TextBox1.Text = ""
        Open AL_ANSIPath(mypath + ComboBox2.Value) For Random As #1 Len = Len(Ha(0))
        HaIndex = 0
        Do
            Get #1, , Ha(HaIndex)
            TextBox2.Text = TextBox2.Text + Ha(HaIndex).Chainage + Chr(13)
            HaIndex = HaIndex + 1
        Loop Until EOF(1)
        Close #1
End Sub

Private Sub CommandButton1_Click()
    UserForm2.Hide
    Dim height As Double
    Dim StartPoint(0 To 2) As Double
    Dim OriginPoint(0 To 2) As Double
    Dim p1 As Variant

    StartPoint(2) = 0
    OriginPoint(0) = 0
    OriginPoint(1) = 0
    OriginPoint(2) = 0
    height = 0.0035
    p1 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.insertionPoint"))
    b = 0
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * b
        
        StartPoint(0) = p1(0) + 0.0196
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(0).Chainage), "0+000.000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        StartPoint(0) = p1(0) + 0.0558
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(0).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
    
    b = b + 1
For a = 0 To index - 3
    If IsNumeric(VA(a).eli) Then
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * b
        
        StartPoint(0) = p1(0) + 0.0196
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a).Chainage), "0+000.000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.0558
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(a).eli, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.0808
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a).KValue) * 100, "0"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * b + 0.0059
        StartPoint(0) = p1(0) + 0.1078
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a - 1).Grade) / 100, "0.0000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * b
        StartPoint(0) = p1(0) + 0.1347
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a).mo), "0.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.1636
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(a).LVC, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.1959
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a - 1).Chainage), "0+000.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.2302
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(a - 1).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.2645
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a + 1).Chainage), "0+000.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(0) = p1(0) + 0.3004
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(a + 1).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
    b = b + 1
    End If
Next

        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * b
        
        StartPoint(0) = p1(0) + 0.0196
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(index - 2).Chainage), "0+000.000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        StartPoint(0) = p1(0) + 0.0558
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(index - 2).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * b + 0.0059
        StartPoint(0) = p1(0) + 0.1078
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(index - 2).Grade) / 100, "0.0000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
Unload Me
End Sub

Private Sub CommandButton2_Click()
    UserForm2.Hide
    Dim height As Double
    Dim StartPoint(0 To 2) As Double
    Dim OriginPoint(0 To 2) As Double
    Dim p1 As Variant

    StartPoint(2) = 0
    OriginPoint(0) = 0
    OriginPoint(1) = 0
    OriginPoint(2) = 0
    height = 0.0035
    p1 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.insertionPoint"))
    b = 0
For a = 0 To HaIndex - 2
        StartPoint(1) = p1(1) - 0.0087 - 0.0116 * b
        Select Case (Mid(Ha(a).TSC, 2, 1))
        Case "T"
        StartPoint(0) = p1(0) + 0.016
        Set anObj = ThisDrawing.ModelSpace.AddText(Ha(a).RadiusCurveType, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        StartPoint(0) = p1(0) + 0.2339
        Set anObj = ThisDrawing.ModelSpace.AddText("INFINITY", StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        Case "S"
        StartPoint(0) = p1(0) + 0.016
        Set anObj = ThisDrawing.ModelSpace.AddText("TRANSITION", StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        StartPoint(0) = p1(0) + 0.2339
        Set anObj = ThisDrawing.ModelSpace.AddText("A", StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(0) = p1(0) + 0.2977
        Select Case (Trim(Ha(a).RadiusCurveType))
        Case "SPIRAL"
        Set anObj = ThisDrawing.ModelSpace.AddText("CLOTHOID", StartPoint, height)
        Case "HALFSINE"
        Set anObj = ThisDrawing.ModelSpace.AddText("HALF SINE", StartPoint, height)
        Case "PARABOLI", "PARABOLA"
        Set anObj = ThisDrawing.ModelSpace.AddText("CUBIC PARABOLA", StartPoint, height)
        Case "CUBICJPN"
        Set anObj = ThisDrawing.ModelSpace.AddText("CUBIC (JPN)", StartPoint, height)
        Case "CUBICECI"
        Set anObj = ThisDrawing.ModelSpace.AddText("CUBIC (CECI)", StartPoint, height)
        Case Else
        Set anObj = ThisDrawing.ModelSpace.AddText(Trim(Ha(a).RadiusCurveType), StartPoint, height)
        End Select
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        Case "C"
        StartPoint(0) = p1(0) + 0.016
        Set anObj = ThisDrawing.ModelSpace.AddText("CIRCLE", StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(0) = p1(0) + 0.045
        Set anObj = ThisDrawing.ModelSpace.AddText("center", StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        ReDim CenterPoint(0 To 2) As Double
            xx = Val(Ha(a).NE.Easting)
            yy = Val(Ha(a).NE.Northing)
            RR = Val(Ha(a).RadiusCurveType)
            DD = Val(Mid(Ha(a).Azimuth, 1, 3))
            MM = Val(Mid(Ha(a).Azimuth, 5, 2))
            ss = Val(Mid(Ha(a).Azimuth, 8, 6))
            alfaa1 = cdms(DD, MM, ss)
            DD = Val(Mid(Ha(a + 1).Azimuth, 1, 3))
            MM = Val(Mid(Ha(a + 1).Azimuth, 5, 2))
            ss = Val(Mid(Ha(a + 1).Azimuth, 8, 6))
            alfaa2 = cdms(DD, MM, ss)
            judg = alfaa2 - alfaa1
         StartPoint(0) = p1(0) + 0.2339
         
        If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
        CenterPoint(0) = tx(xx, yy, alfaa1 - 90, 0, RR, 0)
        CenterPoint(1) = ty(xx, yy, alfaa1 - 90, 0, RR, 0)
        CenterPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText(str(-RR), StartPoint, height)
        Else
        CenterPoint(0) = tx(xx, yy, alfaa1 + 90, 0, RR, 0)
        CenterPoint(1) = ty(xx, yy, alfaa1 + 90, 0, RR, 0)
        CenterPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText(str(RR), StartPoint, height)
        End If
           
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(0) = p1(0) + 0.1148
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(CenterPoint(0), "0.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        StartPoint(0) = p1(0) + 0.1525
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(CenterPoint(1), "0.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
       Case Else
        End Select
        StartPoint(0) = p1(0) + 0.2659
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(Ha(a).length), "0.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        
        StartPoint(1) = p1(1) - 0.0029 - 0.0116 * b
        
        StartPoint(0) = p1(0) + 0.045
        Set anObj = ThisDrawing.ModelSpace.AddText(Ha(a).TSC, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.077
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(Ha(a).Chainage), "0+000.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.1148
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(Ha(a).NE.Easting), "0.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.1525
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(Ha(a).NE.Northing), "0.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.1947
        Set anObj = ThisDrawing.ModelSpace.AddText(Mid(Ha(a).Azimuth, 1, 3) + "%%d" + Mid(Ha(a).Azimuth, 5, 2) + Chr(39) + Mid(Ha(a).Azimuth, 8, 6) + Chr(34), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
    b = b + 1
Next
End Sub

Private Sub CommandButton3_Click()
    UserForm2.Hide
    Dim StartPoint(0 To 2) As Double
    Dim EndPoint(0 To 2) As Double
    Dim height As Double
    
    StartPoint(2) = 0
    EndPoint(2) = 0
    vcno = 101
For a = 0 To index - 3
    If IsNumeric(VA(a).eli) Then
    
    height = 1.75
    
        StartPoint(0) = Val(VA(a - 1).Chainage)
        StartPoint(1) = Val(VA(a - 1).Elevation) * 2.5
        EndPoint(0) = Val(VA(a - 1).Chainage)
        EndPoint(1) = -2.25
        Set anObj = ThisDrawing.ModelSpace.AddLine(StartPoint, EndPoint)
        anObj.color = acGreen
        anObj.Layer = "33"
        StartPoint(0) = Val(VA(a - 1).Chainage) - 2.6
        StartPoint(1) = Val(VA(a - 1).Elevation) * 2.5 + 1.9
        Set anObj = ThisDrawing.ModelSpace.AddText("BVC", StartPoint, height)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "33"
       
        StartPoint(0) = Val(VA(a).Chainage)
        StartPoint(1) = Val(VA(a).Elevation) * 2.5
        EndPoint(0) = Val(VA(a).Chainage)
        EndPoint(1) = -2.25
        Set anObj = ThisDrawing.ModelSpace.AddLine(StartPoint, EndPoint)
        anObj.color = acGreen
        anObj.Layer = "33"
        StartPoint(0) = Val(VA(a).Chainage) - 2.6
        StartPoint(1) = Val(VA(a).Elevation) * 2.5 + 1.9
        Set anObj = ThisDrawing.ModelSpace.AddText("PVI" + Format(vcno, "(000)"), StartPoint, height)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "33"
        
        StartPoint(0) = Val(VA(a + 1).Chainage)
        StartPoint(1) = Val(VA(a + 1).Elevation) * 2.5
        EndPoint(0) = Val(VA(a + 1).Chainage)
        EndPoint(1) = -2.25
        Set anObj = ThisDrawing.ModelSpace.AddLine(StartPoint, EndPoint)
        anObj.color = acGreen
        anObj.Layer = "33"
        StartPoint(0) = Val(VA(a + 1).Chainage) - 2.6
        StartPoint(1) = Val(VA(a + 1).Elevation) * 2.5 + 1.9
        Set anObj = ThisDrawing.ModelSpace.AddText("EVC", StartPoint, height)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "33"
    height = 1.75
        StartPoint(0) = Val(VA(a - 1).Chainage) - 1
        StartPoint(1) = 4.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a - 1).Chainage), "0+000.000"), StartPoint, height)
        anObj.color = acYellow
        anObj.Layer = "33"
        anObj.ScaleFactor = 0.75
        anObj.Rotate StartPoint, WorksheetFunction.PI() / 2
        StartPoint(0) = Val(VA(a - 1).Chainage) - 1
        StartPoint(1) = 28.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a - 1).Elevation), "0.000"), StartPoint, height)
        anObj.color = acYellow
        anObj.Layer = "33"
        anObj.ScaleFactor = 0.75
        anObj.Rotate StartPoint, WorksheetFunction.PI() / 2
        
        StartPoint(0) = Val(VA(a).Chainage) - 1
        StartPoint(1) = 4.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a).Chainage), "0+000.000"), StartPoint, height)
        anObj.color = acYellow
        anObj.Layer = "33"
        anObj.ScaleFactor = 0.75
        anObj.Rotate StartPoint, WorksheetFunction.PI() / 2
        StartPoint(0) = Val(VA(a).Chainage) - 1
        StartPoint(1) = 28.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a).Elevation), "0.000"), StartPoint, height)
        anObj.color = acYellow
        anObj.Layer = "33"
        anObj.ScaleFactor = 0.75
        anObj.Rotate StartPoint, WorksheetFunction.PI() / 2
        
        StartPoint(0) = Val(VA(a + 1).Chainage) - 1
        StartPoint(1) = 4.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a + 1).Chainage), "0+000.000"), StartPoint, height)
        anObj.color = acYellow
        anObj.Layer = "33"
        anObj.ScaleFactor = 0.75
        anObj.Rotate StartPoint, WorksheetFunction.PI() / 2
        StartPoint(0) = Val(VA(a + 1).Chainage) - 1
        StartPoint(1) = 28.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(a + 1).Elevation), "0.000"), StartPoint, height)
        anObj.color = acYellow
        anObj.Layer = "33"
        anObj.ScaleFactor = 0.75
        anObj.Rotate StartPoint, WorksheetFunction.PI() / 2
 height = 1.75
        StartPoint(0) = Val(VA(a).Chainage) + 1
        StartPoint(1) = Val(Int(VA(a).Elevation / 5) * 5) * 2.5 - 2.3141
        Set anObj = ThisDrawing.ModelSpace.AddText("PVI" + Format(vcno, "(000)"), StartPoint, height)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "33"
        StartPoint(1) = StartPoint(1) - 2.445
        Set anObj = ThisDrawing.ModelSpace.AddText("CH=" + Format(Val(VA(a).Chainage), "0+000.000"), StartPoint, height)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "33"
        StartPoint(1) = StartPoint(1) - 2.445
        Set anObj = ThisDrawing.ModelSpace.AddText("EL=" + Format(Val(VA(a).eli), "0.0000"), StartPoint, height)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "33"
        StartPoint(1) = StartPoint(1) - 2.445
        Set anObj = ThisDrawing.ModelSpace.AddText("LVC=" + Format(Val(VA(a).LVC), "0.0000"), StartPoint, height)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "33"
        StartPoint(1) = StartPoint(1) - 2.445
        Set anObj = ThisDrawing.ModelSpace.AddText("R=" + Format(Val(VA(a).KValue) * 100, "0"), StartPoint, height)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "33"
        StartPoint(1) = StartPoint(1) - 2.445
        Set anObj = ThisDrawing.ModelSpace.AddText("Mo=" + Format(Val(VA(a).mo), "0.0000"), StartPoint, height)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "33"
       vcno = vcno + 1
    End If
Next
Unload Me
End Sub

Private Sub CommandButton4_Click()
'Compare and export
    Dim height As Double
    Dim StartPoint(0 To 2) As Double
    Dim OriginPoint(0 To 2) As Double
    Dim p1 As Variant
    Dim VaHeli(0 To 300) As Integer
    Dim VacHeli(0 To 300) As Integer
    Dim pVA(0 To 300) As Integer
    Dim pVAC(0 To 300) As Integer
    
        Open AL_ANSIPath(mypath + Mid(ComboBox1.Value, 1, 5) + "C.ALD") For Random As #1 Len = Len(VAC(0))
        cIndex = 0
        Do
            Get #1, , VAC(cIndex)
            cIndex = cIndex + 1
        Loop Until EOF(1)
        Close #1
        

UserForm2.Hide

    StartPoint(2) = 0
    OriginPoint(0) = 0
    OriginPoint(1) = 0
    OriginPoint(2) = 0
    height = 0.0035
    p1 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.insertionPoint"))
    If Val(VA(0).Chainage) = Val(VAC(0).Chainage) Then
        b = 0
        cb = 0
    End If
    If Val(VA(0).Chainage) < Val(VAC(0).Chainage) Then
        b = 0
        cb = 1
    End If
    If Val(VA(0).Chainage) > Val(VAC(0).Chainage) Then
        b = 1
        cb = 0
    End If
    
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * b
        
        StartPoint(0) = p1(0) + 0.0196 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(0).Chainage), "0+000.000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        StartPoint(0) = p1(0) + 0.0558 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(0).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * cb
        
        StartPoint(0) = p1(0) + 0.0196
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VAC(0).Chainage), "0+000.000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        StartPoint(0) = p1(0) + 0.0558
        Set anObj = ThisDrawing.ModelSpace.AddText(VAC(0).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
    
        
    b = b + 1
    cb = cb + 1
d = 0
For a = 0 To index - 3
    If IsNumeric(VA(a).eli) Then
        VaHeli(d) = a
        d = d + 1
    End If
Next
vaeliq = d
maxindex = d
    
d = 0
For a = 0 To cIndex - 3
    If IsNumeric(VAC(a).eli) Then
        VacHeli(d) = a
        d = d + 1
    End If
Next
vaceliq = d

If d > maxindex Then
    maxindex = d
End If

If b < cb Then
    b = cb
End If

a = 0
e = 0
f = 0
Do
    If Val(VA(VaHeli(e)).Chainage) = Val(VAC(VacHeli(f)).Chainage) Then
        pVA(e) = b
        pVAC(f) = b
        e = e + 1
        f = f + 1
    Else
    If Val(VA(VaHeli(e)).Chainage) > Val(VAC(VacHeli(f)).Chainage) Then
        pVAC(f) = b
        f = f + 1
    Else
    If Val(VA(VaHeli(e)).Chainage) < Val(VAC(VacHeli(f)).Chainage) Then
        pVA(e) = b
        e = e + 1
    End If
    
    End If
    
    End If
    
b = b + 1
a = a + 1
Loop Until e > maxindex + 3 Or f > maxindex + 3
b = 0
For a = 0 To vaeliq - 1
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * pVA(b)
        
        StartPoint(0) = p1(0) + 0.0196 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(VaHeli(a)).Chainage), "0+000.000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.0558 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(VaHeli(a)).eli, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.0808 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(VaHeli(a)).KValue) * 100, "0"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * pVA(b) + 0.0059
        StartPoint(0) = p1(0) + 0.1078 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(VaHeli(a) - 1).Grade) / 100, "0.0000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * pVA(b)
        StartPoint(0) = p1(0) + 0.1347 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(VaHeli(a)).mo), "0.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.1636 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(VaHeli(a)).LVC, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.1959 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(VaHeli(a) - 1).Chainage), "0+000.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.2302 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(VaHeli(a) - 1).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.2645 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(VaHeli(a) + 1).Chainage), "0+000.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(0) = p1(0) + 0.3004 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(VaHeli(a) + 1).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
    b = b + 1
Next

b = 0
For a = 0 To vaceliq - 1
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * pVAC(b)
        
        StartPoint(0) = p1(0) + 0.0196
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VAC(VacHeli(a)).Chainage), "0+000.000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.0558
        Set anObj = ThisDrawing.ModelSpace.AddText(VAC(VacHeli(a)).eli, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.0808
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VAC(VacHeli(a)).KValue) * 100, "0"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * pVAC(b) + 0.0059
        StartPoint(0) = p1(0) + 0.1078
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VAC(VacHeli(a) - 1).Grade) / 100, "0.0000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * pVAC(b)
        StartPoint(0) = p1(0) + 0.1347
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VAC(VacHeli(a)).mo), "0.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.1636
        Set anObj = ThisDrawing.ModelSpace.AddText(VAC(VacHeli(a)).LVC, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.1959
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VAC(VacHeli(a) - 1).Chainage), "0+000.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.2302
        Set anObj = ThisDrawing.ModelSpace.AddText(VAC(VacHeli(a) - 1).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        
        StartPoint(0) = p1(0) + 0.2645
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VAC(VacHeli(a) + 1).Chainage), "0+000.00000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(0) = p1(0) + 0.3004
        Set anObj = ThisDrawing.ModelSpace.AddText(VAC(VacHeli(a) + 1).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
    b = b + 1
Next

        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * (pVA(vaeliq - 1) + 1)
        
        StartPoint(0) = p1(0) + 0.0196 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(index - 2).Chainage), "0+000.000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        StartPoint(0) = p1(0) + 0.0558 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(VA(index - 2).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * (pVA(vaceliq - 1) + 1) + 0.0059
        StartPoint(0) = p1(0) + 0.1078 + 0.35
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VA(index - 2).Grade) / 100, "0.0000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen

        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * (pVAC(vaceliq - 1) + 1)
        
        StartPoint(0) = p1(0) + 0.0196
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VAC(cIndex - 2).Chainage), "0+000.000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
        StartPoint(0) = p1(0) + 0.0558
        Set anObj = ThisDrawing.ModelSpace.AddText(VAC(cIndex - 2).Elevation, StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
            
        StartPoint(1) = p1(1) - 0.00295 - 0.0118 * (pVAC(vaceliq - 1) + 1) + 0.0059
        StartPoint(0) = p1(0) + 0.1078
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(Val(VAC(cIndex - 2).Grade) / 100, "0.0000"), StartPoint, height)
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, StartPoint
            anObj.ScaleFactor = 0.75
            anObj.color = acGreen
Unload Me
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
mypath = ProgramPath + "\AlignmentTools\DataTable\" ' Specify the path.
Myname = DirFirst(mypath + "*.ald") ' Find the first subdirectory.
Do While Myname <> ""   ' Run the loop.
    ' Skip the current and parent directories.
    If Myname <> "." And Myname <> ".." Then
        ' Use a bit comparison to make sure MyName is a directory.

        If Mid(Myname, 5, 1) = "V" Or Mid(Myname, 5, 1) = "v" Then
            ComboBox1.AddItem Myname  ' Display the directory name.
        End If
    End If
    Myname = DirNext()    ' Find the next directory.
Loop
    ComboBox1.ListIndex = 0

Myname = DirFirst(mypath + "*.ald") ' Find the first subdirectory.
Do While Myname <> ""   ' Run the loop.
    ' Skip the current and parent directories.
    If Myname <> "." And Myname <> ".." Then
        ' Use a bit comparison to make sure MyName is a directory.

        If Mid(Myname, 5, 1) = "H" Or Mid(Myname, 5, 1) = "h" Then
            ComboBox2.AddItem Myname  ' Display the directory name.
        End If
    End If
    Myname = DirNext()    ' Find the next directory.
Loop
    ComboBox2.ListIndex = 0
End Sub
