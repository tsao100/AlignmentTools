


Private Sub CommandButton1_Click()
    Dim Object As Object
    Dim pt1 As Variant
    Dim pt2 As Variant
    Dim p1 As Variant
    Dim p2 As Variant
    Dim PickedPoint As Variant, TransMatrix As Variant, ContextData As Variant
    Dim HasContextData As String
    
    Dim StartAzimuth As Double
    Dim EndRadius As Double
    Dim StartPt As Variant
    
    Dim DataType(0 To 7) As Integer
    Dim Data(0 To 7) As Variant
    Dim Point1(0 To 2) As Double
    Dim Point2(0 To 2) As Double
    
    Dim xdataType As Variant
    Dim xdataValue As Variant
    Dim appName As String

    ' Initialize all the xdata value. Note that first data in the list should be
    ' application name and first datatype code should be 1001
    DataType(0) = 1001: Data(0) = "TRACK"
    DataType(1) = 1000: Data(1) = "TRIAL.ALD"
    DataType(2) = 1070: Data(2) = 1000
    DataType(3) = 1040: Data(3) = 0#  'amzStart
    DataType(4) = 1041: Data(4) = 0#  'amzEnd
    DataType(5) = 1042: Data(5) = 0#  'length
    DataType(6) = 1040: Data(6) = 0#  'RadiusStart
    DataType(7) = 1040: Data(7) = 0#  'RadiusEnd

Me.Hide
On Error GoTo Finish
Again:
    ThisDrawing.Utility.GetEntity Object, PickedPoint, "Select an object"
    Select Case Object.EntityName
    Case "AcDbLine"
        pt1 = Object.StartPoint
        pt2 = Object.EndPoint
        If rtopr(pt1(0) - PickedPoint(0), pt1(1) - PickedPoint(1)) <= rtopr(pt2(0) - PickedPoint(0), pt2(1) - PickedPoint(1)) Then
            StartPt = pt1
            StartAzimuth = amz(WorksheetFunction.Degrees(Object.Angle) - 180)
        Else
            StartPt = pt2
            StartAzimuth = amz(WorksheetFunction.Degrees(Object.Angle))
        End If
        R1 = TextBox2.Value
    Case "AcDbArc"
        pt1 = Object.StartPoint
        pt2 = Object.EndPoint
        If rtopr(pt1(0) - PickedPoint(0), pt1(1) - PickedPoint(1)) <= rtopr(pt2(0) - PickedPoint(0), pt2(1) - PickedPoint(1)) Then
            StartPt = pt1
            StartAzimuth = amz(WorksheetFunction.Degrees(Object.startAngle) - 90)
            EndAzimuth = amz(WorksheetFunction.Degrees(Object.endAngle) - 90)
        Else
            StartPt = pt2
            StartAzimuth = amz(WorksheetFunction.Degrees(Object.endAngle) + 90)
            EndAzimuth = amz(WorksheetFunction.Degrees(Object.startAngle) + 90)
        End If
        If TextBox2.Text = "" Then
            R1 = -Object.Radius * LeftRightByAzimuth(EndAzimuth, StartAzimuth)
        Else
            R1 = Object.Radius * LeftRightByAzimuth(EndAzimuth, StartAzimuth)
            If Abs(TextBox2.Value) > Abs(R1) Then R1 = -R1
        End If
        If TextBox2.Value <> "" Then
            If (Abs(TextBox2.Value) = Abs(R1)) Then
                MsgBox AL_T("msg.theStartAndEndRadii"), , AL_T("msg.error")
                GoTo Again
            End If
        End If
    Case "AcDb2dPolyline"
        Object.GetXData appName, xdataType, xdataValue
        
        If IsEmpty(xdataValue) Then
            MsgBox AL_T("msg.thePolylineHasNoExtended")
            Exit Sub
        Else
            retCoord = Object.Coordinates
            b = LBound(retCoord)
            t = UBound(retCoord)
            
            
            Point1(0) = retCoord(b)
            Point1(1) = retCoord(b + 1)
            Point2(0) = retCoord(t - 2)
            Point2(1) = retCoord(t - 1)
            pt1 = Point1
            pt2 = Point2
            If rtopr(pt1(0) - PickedPoint(0), pt1(1) - PickedPoint(1)) <= rtopr(pt2(0) - PickedPoint(0), pt2(1) - PickedPoint(1)) Then
                StartPt = pt1
                StartAzimuth = xdataValue(3) + 180
                R1 = xdataValue(6) * LeftRightByAzimuth(xdataValue(4), xdataValue(3))
            Else
                StartPt = pt2
                StartAzimuth = xdataValue(4) + 180
                R1 = xdataValue(7) * LeftRightByAzimuth(xdataValue(3), xdataValue(4))
            End If
            If R1 = 0 Then R1 = TextBox2.Value
        End If
    Case Else
    End Select
    p1 = pt1
    p2 = StartPt
    ptno = 0
    
    If TextBox2.Text = "" Then
        StartCh = 0
    Else
        If Abs(TextBox2.Value) > Abs(R1) Then
            StartCh = Abs(R1) * TextBox1.Value / Abs(TextBox2.Value)
        Else
            StartCh = Abs(TextBox2.Value * TextBox1.Value / R1)
        End If
        If Abs(TextBox2.Value) = Abs(R1) Then StartCh = 0
    End If
    Angleoftransition = StartAzimuth
    
    If TextBox2.Text = "" Then
        angleoftangent = sa(0, TextBox1.Value, -R1, TextBox1.Value, Angleoftransition, ComboBox1.Text)
        angleofStartCh = angleoftangent
    Else
        If Abs(TextBox2.Value) > Abs(R1) Then
            angleoftangent = sa(0, TextBox1.Value, -R1, TextBox1.Value, Angleoftransition, ComboBox1.Text)
            angleofStartCh = angleoftangent
        Else
            angleoftangent = sa(0, StartCh, Abs(TextBox2.Value) * Sgn(-R1), TextBox1.Value, Angleoftransition, ComboBox1.Text)
            angleofStartCh = angleoftangent
        End If
    End If

    
    RoundLength = WorksheetFunction.RoundDown(TextBox1.Value - StartCh, 0)
    RoundWholeLength = WorksheetFunction.RoundDown(TextBox1.Value, 0)
    ptno = RoundLength + 1
    Interval = (TextBox1.Value - StartCh) / (ptno - 1)
    
    ReDim pts(0 To (ptno) * 3 - 1) As Double
    
   
    If TextBox2.Text = "" Then
        angleofStartCh = angleofStartCh + 180
        OffsetX = sx(p2(0), p2(1), 0, TextBox1.Value, R1, TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - p2(0)
        OffsetY = sy(p2(0), p2(1), 0, TextBox1.Value, R1, TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - p2(1)
    Else
        If Abs(TextBox2.Value) > Abs(R1) Then
            angleofStartCh = angleofStartCh + 180
            OffsetX = sx(p2(0), p2(1), 0, TextBox1.Value, R1, TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - p2(0)
            OffsetY = sy(p2(0), p2(1), 0, TextBox1.Value, R1, TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - p2(1)
        Else
            angleofStartCh = angleofStartCh
            OffsetX = sx(p2(0), p2(1), 0, StartCh, Abs(TextBox2.Value) * Sgn(R1), TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - p2(0)
            OffsetY = sy(p2(0), p2(1), 0, StartCh, Abs(TextBox2.Value) * Sgn(R1), TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - p2(1)
        End If
    End If
    
    If TextBox2.Text = "" Then
         For i = 0 To ptno - 1 Step 1
            a = StartCh + i * Interval
            pts(3 * i + 0) = sx(p2(0), p2(1), 1#, 1# + a, R1, TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - OffsetX
            pts(3 * i + 1) = sy(p2(0), p2(1), 1#, 1# + a, R1, TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - OffsetY
            pts(3 * i + 2) = 0
        Next
    Else
        If Abs(TextBox2.Value) > Abs(R1) Then
            For i = 0 To ptno - 1 Step 1
                a = StartCh + i * Interval
                pts(3 * i + 0) = sx(p2(0), p2(1), 0, a, R1, TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - OffsetX
                pts(3 * i + 1) = sy(p2(0), p2(1), 0, a, R1, TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - OffsetY
                pts(3 * i + 2) = 0
            Next
        Else
            For i = 0 To ptno - 1 Step 1
                a = StartCh + i * Interval
                pts(3 * i + 0) = sx(p2(0), p2(1), 0, a, Abs(TextBox2.Value) * Sgn(R1), TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - OffsetX
                pts(3 * i + 1) = sy(p2(0), p2(1), 0, a, Abs(TextBox2.Value) * Sgn(R1), TextBox1.Value, 0, angleofStartCh, ComboBox1.Text) - OffsetY
                pts(3 * i + 2) = 0
            Next
        End If
    End If
    
    Point1(0) = pts(0)
    Point1(1) = pts(1)
'    Set anObj = ThisDrawing.ModelSpace.AddCircle(Point1, 3)
    
    If TextBox2.Text = "" Then
        Data(3) = normal(angleoftangent + 180) 'Direction of the amzEnd polyline from start to end
        Data(4) = normal(StartAzimuth + 180) 'amzStart
        Data(5) = TextBox1.Value      'length
        Data(6) = 0#  'RadiusStart
        Data(7) = Abs(R1) 'RadiusEnd
    Else
        If Abs(TextBox2.Value) > Abs(R1) Then
            Data(3) = normal(sa(0, StartCh, R1, TextBox1.Value, angleofStartCh, ComboBox1.Text))   'amzEnd
            Data(4) = normal(StartAzimuth + 180) 'amzStart
            Data(5) = TextBox1.Value - StartCh      'length
            Data(6) = Abs(TextBox2.Value) 'RadiusEnd
            Data(7) = Abs(R1) 'RadiusStart
        Else
            Data(3) = normal(StartAzimuth) 'amzStart
            Data(4) = normal(sa(0, TextBox1.Value, Abs(TextBox2.Value) * Sgn(R1), TextBox1.Value, angleofStartCh, ComboBox1.Text)) 'amzEnd
            Data(5) = TextBox1.Value - StartCh      'length
            Data(6) = Abs(R1) 'RadiusStart
            Data(7) = Abs(TextBox2.Value) 'RadiusEnd
        End If
    End If
    
    

    Set anObj = ThisDrawing.ModelSpace.AddPolyline(pts)
    
    ' The following code attaches xdata to an object
    anObj.SetXData DataType, Data
    anObj.LinetypeGeneration = True
    anObj.Type = acFitCurvePoly
    
    
    If CheckBox1.Value Then 'Reverse azimuth
        anObj.color = acGreen
    Else
        anObj.color = acCyan
    End If

    StartAzimuth = sa(0, StartCh, R1, TextBox1.Value, angleofStartCh, ComboBox1.Text)
    
    If TextBox2.Text = "" Then
        StartPt(0) = pts(0)
        StartPt(1) = pts(1)
        pt2(0) = tx(StartPt(0), StartPt(1), angleoftangent, 0, TextBox3.Value, 0)
        pt2(1) = ty(StartPt(0), StartPt(1), angleoftangent, 0, TextBox3.Value, 0)
        Set anObj = ThisDrawing.ModelSpace.AddLine(StartPt, pt2)
        anObj.color = acRed
    Else
        If Abs(TextBox2.Value) > Abs(R1) Then
            StartPt(0) = pts(0)
            StartPt(1) = pts(1)
            CurveRadius = Abs(TextBox2.Value) * Sgn(-R1)
            StartAzimuth = StartAzimuth + 180
        Else
            StartPt(0) = pts(3 * ptno - 3)
            StartPt(1) = pts(3 * ptno - 2)
            CurveRadius = Abs(TextBox2.Value) * Sgn(R1)
            StartAzimuth = sa(0, TextBox1.Value, CurveRadius, TextBox1.Value, angleofStartCh, ComboBox1.Text)
        End If
        If CurveRadius < 0 Then
            pt2(0) = tx(StartPt(0), StartPt(1), StartAzimuth - 90, 0, -CurveRadius, 0)
            pt2(1) = ty(StartPt(0), StartPt(1), StartAzimuth - 90, 0, -CurveRadius, 0)
            pt2(2) = 0
            stang = WorksheetFunction.Radians(amz(StartAzimuth + 90))
            endang = stang + Val(TextBox3.Value) / (-CurveRadius)
        Else
            pt2(0) = tx(StartPt(0), StartPt(1), StartAzimuth + 90, 0, CurveRadius, 0)
            pt2(1) = ty(StartPt(0), StartPt(1), StartAzimuth + 90, 0, CurveRadius, 0)
            pt2(2) = 0
            alfaa2 = CA(0, 0, 0, StartAzimuth, CurveRadius, Val(TextBox3.Value), 0)
            stang = WorksheetFunction.Radians(amz(alfaa2 - 90))
            endang = stang + Val(TextBox3.Value) / CurveRadius
        End If
        Set anObj = ThisDrawing.ModelSpace.AddArc(pt2, Abs(CurveRadius), stang, endang)
        anObj.color = acBlue
    End If
'    TextBox1.Value = TextBox1.Value + 20
'    TextBox2.Value = TextBox2.Value + 5
GoTo Again
Finish:
Unload Me
End Sub

Private Sub CommandButton2_Click()
Me.Hide
On Error GoTo Finish
Again:
Call PutNextCurveOnEntity(Val(TextBox6.Value), Val(TextBox5.Value))
GoTo Again
Finish:
Unload Me
End Sub

Private Sub CommandButton3_Click()
Me.Hide
On Error GoTo Finish
Do
Call PutNextStraightOnEntity(Val(TextBox7.Value))
Loop
Finish:
Unload Me
End Sub


Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    ComboBox1.AddItem "SPIRAL"
    ComboBox1.AddItem "HALFSINE"
    ComboBox1.AddItem "PARABOLI"
    ComboBox1.AddItem "CUBICJPN"
    ComboBox1.AddItem "CUBICECI"
    ComboBox1.Text = "SPIRAL"

Dim fso
Set fso = CreateObject("Scripting.FileSystemObject")
If fso.FileExists(ProgramPath + "\AlignmentTools\ini\CreateTransitionCurve.ini") Then

    Open AL_ANSIPath(ProgramPath + "\AlignmentTools\ini\CreateTransitionCurve.ini") For Input As #1
        Line Input #1, temp
        ComboBox1.ListIndex = Val(temp)
        Line Input #1, temp
        TextBox1.Text = temp
        Line Input #1, temp
        TextBox2.Text = temp
        Line Input #1, temp
        TextBox3.Text = temp
        Line Input #1, temp
        TextBox5.Text = temp
        Line Input #1, temp
        TextBox6.Text = temp
        Line Input #1, temp
        TextBox7.Text = temp
    Close #1
End If
End Sub

Private Sub UserForm_Terminate()
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\ini\CreateTransitionCurve.ini") For Output As #1
    Print #1, ComboBox1.ListIndex
    Print #1, TextBox1.Text
    Print #1, TextBox2.Text
    Print #1, TextBox3.Text
    Print #1, TextBox5.Text
    Print #1, TextBox6.Text
    Print #1, TextBox7.Text
Close
End Sub
