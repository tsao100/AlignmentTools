
'Create Alignment using IP method

'Data structure
Private Type NE
    Easting As Double
    Northing As Double
End Type

Private Type IPLineData
    StartNE As NE
    EndNE As NE
    StartAzimuth As Double
    EndAzimuth As Double
    length As Double
End Type

Dim IntervalValue As Double
Dim ed(0 To 1) As IPLineData
Dim pt1(0 To 2) As Double
Dim pt2(0 To 2) As Double
Dim pt3(0 To 2) As Double
Dim Greenlight As Boolean
Dim Point1(0 To 2) As Double
Dim Point2(0 To 2) As Double



Private Sub CheckBox3_Click()

End Sub

Private Sub ComboBox1_Change()
If ComboBox1.Text = "NONE" Then
    TextBox1.Text = "0"
    TextBox1.Enabled = False
Else
    TextBox1.Enabled = True
End If
End Sub

Private Sub ComboBox2_Change()
If ComboBox2.Text = "NONE" Then
    TextBox3.Text = "0"
    TextBox3.Enabled = False
Else
    TextBox3.Enabled = True
End If
End Sub

Private Sub CommandButton1_Click()
Greenlight = True
Call TryTofit
Unload Me
End Sub



Private Sub CommandButton2_Click()
If CheckBox1.Value = True Then
    TextBox1.Value = TextBox1.Value - IntervalValue
    'TextBox3.Value = TextBox1.Value
End If
If CheckBox2.Value = True Then
    TextBox2.Value = TextBox2.Value - IntervalValue
End If
If CheckBox3.Value = True Then
    TextBox3.Value = TextBox3.Value - IntervalValue
End If
Call TryTofit
End Sub

Private Sub CommandButton3_Click()
If CheckBox1.Value = True Then
    TextBox1.Value = TextBox1.Value + IntervalValue
    'TextBox3.Value = TextBox1.Value
End If
If CheckBox2.Value = True Then
    TextBox2.Value = TextBox2.Value + IntervalValue
End If
If CheckBox3.Value = True Then
    TextBox3.Value = TextBox3.Value + IntervalValue
End If

Call TryTofit
End Sub

Private Sub CommandButton4_Click()
TextBox1.Value = TextBox3.Value
Call TryTofit
End Sub

Private Sub CommandButton5_Click()
TextBox3.Value = TextBox1.Value
Call TryTofit
End Sub


Private Sub CommandButton6_Click()
TextBox2.Value = Val(TextBox2.Value) + Val(TextBox4.Value)
Call TryTofit
End Sub

Private Sub CommandButton7_Click()
TextBox2.Value = Val(TextBox2.Value) - Val(TextBox4.Value)
Call TryTofit
End Sub

Private Sub CommandButton8_Click()
Me.Hide
For a = 40 To 80
    For b = 40 To 80
        TextBox1.Value = a
        TextBox3.Value = b
        DoEvents
        Call TryTofit
        ThisDrawing.Regen acActiveViewport
    Next
Next
End Sub

Private Sub Label11_Click()

End Sub

Private Sub OptionButton1_Click()
    IntervalValue = 10000
End Sub
Private Sub OptionButton2_Click()
    IntervalValue = 1000
End Sub
Private Sub OptionButton3_Click()
    IntervalValue = 100
End Sub
Private Sub OptionButton4_Click()
    IntervalValue = 10
End Sub
Private Sub OptionButton5_Click()
    IntervalValue = 1
End Sub
Private Sub OptionButton6_Click()
    IntervalValue = 0.1
End Sub
Private Sub OptionButton7_Click()
    IntervalValue = 0.01
End Sub
Private Sub OptionButton8_Click()
    IntervalValue = 0.001
End Sub
Private Sub OptionButton9_Click()
    IntervalValue = 0.0001
End Sub
Private Sub OptionButton10_Click()
    IntervalValue = 0.00001
End Sub

Private Sub TextBox1_Change()

End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
   Dim fso
   Set fso = CreateObject("Scripting.FileSystemObject")
    ComboBox1.AddItem "NONE"
    ComboBox1.AddItem "SPIRAL"
    ComboBox1.AddItem "HALFSINE"
    ComboBox1.AddItem "PARABOLI"
    ComboBox1.AddItem "CUBICJPN"
    ComboBox1.AddItem "CUBICECI"
    ComboBox1.Text = "SPIRAL"
    ComboBox2.AddItem "NONE"
    ComboBox2.AddItem "SPIRAL"
    ComboBox2.AddItem "HALFSINE"
    ComboBox2.AddItem "PARABOLI"
    ComboBox2.AddItem "CUBICJPN"
    ComboBox2.AddItem "CUBICECI"
    ComboBox2.Text = "SPIRAL"
   If (fso.FileExists(ProgramPath + "\AlignmentTools\ini\CurveDataInput.ini")) Then
        Open AL_ANSIPath(ProgramPath + "\AlignmentTools\ini\CurveDataInput.ini") For Input As #1
            Line Input #1, temp
            ComboBox1.Text = temp
            Line Input #1, temp
            ComboBox2.Text = temp
            Line Input #1, temp
            TextBox1.Text = temp
            Line Input #1, temp
            TextBox2.Text = temp
            Line Input #1, temp
            TextBox3.Text = temp
            Line Input #1, temp
            TextBox4.Text = temp
        Close #1
   End If
   
IntervalValue = 0.1
Greenlight = False
Call GetCurve

End Sub

Private Sub UserForm_Terminate()
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\ini\CurveDataInput.ini") For Output As #1
    Print #1, ComboBox1.Text
    Print #1, ComboBox2.Text
    Print #1, TextBox1.Text
    Print #1, TextBox2.Text
    Print #1, TextBox3.Text
    Print #1, TextBox4.Text
Close #1

End Sub

Private Sub GetCurve()
Dim Point1(0 To 2) As Double
Dim Point2(0 To 2) As Double
    DelSS "Curves"
    DelSS "Lines"
On Error GoTo continue
    ThisDrawing.SelectionSets("Curves").Delete
continue:
    Set sset1 = ThisDrawing.SelectionSets.Add("Lines")
    ThisDrawing.Utility.Prompt (Chr(13) & AL_T("prm.selectTheFirstLineThen"))
    sset1.SelectOnScreen
'make 2 line intersect with each other
    LinePt1 = sset1.Item(0).IntersectWith(sset1.Item(1), acExtendBoth)
    If Distance(sset1.Item(0).StartPoint, LinePt1) < Distance(sset1.Item(0).EndPoint, LinePt1) Then
        sset1.Item(0).StartPoint = sset1.Item(0).EndPoint
    End If
    sset1.Item(0).EndPoint = LinePt1
    If Distance(sset1.Item(1).StartPoint, LinePt1) > Distance(sset1.Item(1).EndPoint, LinePt1) Then
        sset1.Item(1).EndPoint = sset1.Item(1).StartPoint
    End If
    sset1.Item(1).StartPoint = LinePt1

    
EleIndex = 0
For Each segm In sset1
Select Case (segm.EntityName)
Case "AcDbLine"
    StartPoint = segm.StartPoint
    EndPoint = segm.EndPoint
    EleAngle1 = segm.Angle
    EleLength = segm.length
    
    ed(EleIndex).StartAzimuth = amz(WorksheetFunction.Degrees(EleAngle1))
    ed(EleIndex).EndAzimuth = amz(WorksheetFunction.Degrees(EleAngle1))
    ed(EleIndex).EndNE.Easting = EndPoint(0)
    ed(EleIndex).EndNE.Northing = EndPoint(1)
    ed(EleIndex).StartNE.Easting = StartPoint(0)
    ed(EleIndex).StartNE.Northing = StartPoint(1)
    ed(EleIndex).length = EleLength
    
    EleIndex = EleIndex + 1
Case Else
End Select
Next

    
    'Find the beginning point of a alignment
bFind = False
            If (ed(0).EndNE.Easting = ed(1).EndNE.Easting Or ed(0).EndNE.Easting = ed(1).StartNE.Easting) _
            And (ed(0).EndNE.Northing = ed(1).EndNE.Northing Or ed(0).EndNE.Northing = ed(1).StartNE.Northing) Then
                bFind = True
            End If
        
    If Not bFind Then
        temp = ed(0).EndNE.Easting
        ed(0).EndNE.Easting = ed(0).StartNE.Easting
        ed(0).StartNE.Easting = temp
        
        temp = ed(0).EndNE.Northing
        ed(0).EndNE.Northing = ed(0).StartNE.Northing
        ed(0).StartNE.Northing = temp
        
        temp = normal(ed(0).StartAzimuth + 180)
        ed(0).StartAzimuth = normal(ed(0).EndAzimuth + 180)
        ed(0).EndAzimuth = temp
    End If

bFind = False
            If (ed(0).EndNE.Easting = ed(1).StartNE.Easting) _
            And (ed(0).EndNE.Northing = ed(1).StartNE.Northing) Then
                bFind = True
            End If
        
    If Not bFind Then
        temp = ed(1).EndNE.Easting
        ed(1).EndNE.Easting = ed(1).StartNE.Easting
        ed(1).StartNE.Easting = temp
        
        temp = ed(1).EndNE.Northing
        ed(1).EndNE.Northing = ed(1).StartNE.Northing
        ed(1).StartNE.Northing = temp
        
        temp = normal(ed(1).StartAzimuth + 180)
        ed(1).StartAzimuth = normal(ed(1).EndAzimuth + 180)
        ed(1).EndAzimuth = temp
    End If
    Call getarc
    sset1.Erase
    sset1.Delete
End Sub

Sub getarc()
On Error GoTo continue1
    ThisDrawing.SelectionSets("Curves").Delete
continue1:
    Set sset = ThisDrawing.SelectionSets.Add("Curves")
    ThisDrawing.Utility.Prompt (Chr(13) & AL_T("prm.selectACircularCurveOr"))
    sset.SelectOnScreen
    
For Each segm In sset
Select Case (segm.EntityName)
Case "AcDbArc"
    StartPoint = segm.StartPoint
    EndPoint = segm.EndPoint
    CenterPoint = segm.center
    EleAngle1 = segm.startAngle
    EleLength = segm.ArcLength
    EleRadius = segm.Radius
    StartAzimuth = amz(WorksheetFunction.Degrees(EleAngle1) + 90)
    
    pt1(0) = StartPoint(0)
    pt1(1) = StartPoint(1)
    pt1(2) = 0
    
    pt2(0) = EndPoint(0)
    pt2(1) = EndPoint(1)
    pt2(2) = 0
    
    X2 = tx(pt1(0), pt1(1), StartAzimuth, 0, 1, 0)
    Y2 = ty(pt1(0), pt1(1), StartAzimuth, 0, 1, 0)
    
    LorR = LeftRight(pt1(0), pt1(1), X2, Y2, pt2(0), pt2(1))
    
    pt3(0) = CX(pt1(0), pt1(1), 0, StartAzimuth, LorR * EleRadius, EleLength / 2, 0)
    pt3(1) = CY(pt1(0), pt1(1), 0, StartAzimuth, LorR * EleRadius, EleLength / 2, 0)
    pt3(2) = 0
   
    TextBox2.Value = segm.Radius
Case Else
End Select
Next
    sset.Delete

End Sub

Sub TryTofit()
Dim Amz1 As Double, Amz2 As Double
Dim DataType(0 To 7) As Integer
Dim Data(0 To 7) As Variant
' Initialize all the xdata value. Note that first data in the list should be
' application name and first datatype code should be 1001
DataType(0) = 1001: Data(0) = "TRACK"
DataType(1) = 1000: Data(1) = "X101H.ALD"
DataType(2) = 1070: Data(2) = 1000
DataType(3) = 1040: Data(3) = 0#  'amzStart
DataType(4) = 1041: Data(4) = 0#  'amzEnd
DataType(5) = 1042: Data(5) = 0#  'length
DataType(6) = 1040: Data(6) = 0#  'length
DataType(7) = 1040: Data(7) = 0#  'length

cox1 = ed(0).StartNE.Easting
coy1 = ed(0).StartNE.Northing
cox2 = ed(0).EndNE.Easting
coy2 = ed(0).EndNE.Northing
cox3 = ed(1).EndNE.Easting
coy3 = ed(1).EndNE.Northing
    S1type = ComboBox1.Text
    S2type = ComboBox2.Text
    S1 = TextBox1.Value
    R1 = TextBox2.Value
    S2 = TextBox3.Value


d1 = ed(0).length
d2 = ed(1).length
Amz1 = ed(0).StartAzimuth
Amz2 = ed(1).StartAzimuth
a1 = AngleofTwoAmz(Amz1, Amz2)
R1 = R1 * LeftRightofTwoAmz(Amz1, Amz2)
a1 = Abs(a1)

If S1type = "NONE" Then
    cox4 = cox1
    coy4 = coy1
    amz3 = Amz1
    S1 = 0
    angle1 = 0
Else
    cox4 = sx(cox1, coy1, 0, S1, R1, S1, 0, Amz1, S1type)
    coy4 = sy(cox1, coy1, 0, S1, R1, S1, 0, Amz1, S1type)
    amz3 = sa(0, S1, R1, S1, Amz1, S1type)
    angle1 = Abs(sa(0, S1, R1, S1, 0, S1type))
End If

If S2type = "NONE" Then
    angle2 = 0
Else
    angle2 = Abs(sa(0, S2, R1, S2, 0, S2type))
End If
cl1 = Abs(R1 * ((a1 - angle1 - angle2) / 180 * WorksheetFunction.PI()))
cox5 = CX(cox4, coy4, 0, amz3, R1, cl1, 0)
coy5 = CY(cox4, coy4, 0, amz3, R1, cl1, 0)
tex1 = cox4
tey1 = coy4
amz4 = CA(tex1, tey1, 0, amz3, R1, cl1, 0)

If S2type = "NONE" Then
    cox6 = cox5
    coy6 = coy5
    S2 = 0
Else
    d3 = Abs(sx(0, 0, 0, S2, R1, S2, 0, 0, S2type)) * Abs(R1) / R1
    d4 = Abs(sy(0, 0, 0, S2, R1, S2, 0, 0, S2type))
    cox6 = tx(cox5, coy5, Amz2, 0, d4, -d3)
    coy6 = ty(cox5, coy5, Amz2, 0, d4, -d3)
End If

d5 = tw(cox2, coy2, Amz2, 0, cox6, coy6) / Sin(WorksheetFunction.Radians(a1)) * Abs(R1) / R1

cox7 = tx(cox1, coy1, Amz1, 0, d5, 0)
coy7 = ty(cox1, coy1, Amz1, 0, d5, 0)

If S1type = "NONE" Then
    cox4 = cox7
    coy4 = coy7
    amz3 = Amz1
    S1 = 0
    angle1 = 0
Else
    cox4 = sx(cox7, coy7, 0, S1, R1, S1, 0, Amz1, S1type)
    coy4 = sy(cox7, coy7, 0, S1, R1, S1, 0, Amz1, S1type)
    amz3 = sa(0, S1, R1, S1, Amz1, S1type)
    angle1 = Abs(sa(0, S1, R1, S1, 0, S1type))
End If

If S2type = "NONE" Then
    angle2 = 0
Else
    angle2 = Abs(sa(0, S2, R1, S2, 0, S2type))
End If
cl1 = Abs(R1 * ((a1 - angle1 - angle2) / 180 * WorksheetFunction.PI()))
cox5 = CX(cox4, coy4, 0, amz3, R1, cl1, 0)
coy5 = CY(cox4, coy4, 0, amz3, R1, cl1, 0)

'Point1(0) = tx(cox4, coy4, amz3, 0, 0, R1)
'Point1(1) = ty(cox4, coy4, amz3, 0, 0, R1)
'Point1(2) = 0
'
'ThisDrawing.ModelSpace.AddPoint Point1

Label9.Caption = Format(CW(cox4, coy4, 0, amz3, R1, pt1(0), pt1(1)), "0.00000")
Label10.Caption = Format(CW(cox4, coy4, 0, amz3, R1, pt2(0), pt2(1)), "0.00000")
Label11.Caption = Format(CW(cox4, coy4, 0, amz3, R1, pt3(0), pt3(1)), "0.00000")

tex1 = cox4
tey1 = coy4
amz4 = CA(tex1, tey1, 0, amz3, R1, cl1, 0)

If S2type = "NONE" Then
    cox6 = cox5
    coy6 = coy5
    S2 = 0
Else
    d3 = Abs(sx(0, 0, 0, S2, R1, S2, 0, 0, S2type)) * Abs(R1) / R1
    d4 = Abs(sy(0, 0, 0, S2, R1, S2, 0, 0, S2type))
    cox6 = tx(cox5, coy5, Amz2, 0, d4, -d3)
    coy6 = ty(cox5, coy5, Amz2, 0, d4, -d3)
End If

Label12.Caption = Format(rtopr(cox1 - cox7, coy1 - coy7), "0.00000")

If Greenlight = True Then 'Curve fit the requirement, below code will draw the curve

Point1(0) = cox1
Point1(1) = coy1
Point2(0) = cox7
Point2(1) = coy7
Set anObj = ThisDrawing.ModelSpace.AddLine(Point1, Point2)
anObj.color = acRed

Point1(0) = ed(1).EndNE.Easting
Point1(1) = ed(1).EndNE.Northing
Point2(0) = cox6
Point2(1) = coy6
Set anObj = ThisDrawing.ModelSpace.AddLine(Point1, Point2)
anObj.color = acRed

        ReDim CenterPoint(0 To 2) As Double
        Dim stang As Double
        Dim endang As Double
            xx = cox4
            yy = coy4
            RR = Abs(R1)
            alfaa1 = amz3
            alfaa2 = amz4
            judg = amz4 - amz3
        If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
        CenterPoint(0) = tx(xx, yy, alfaa1 - 90, 0, RR, 0)
        CenterPoint(1) = ty(xx, yy, alfaa1 - 90, 0, RR, 0)
        CenterPoint(2) = 0
        stang = WorksheetFunction.Radians(amz(alfaa1 + 90))
        endang = stang + cl1 / RR
        Else
        CenterPoint(0) = tx(xx, yy, alfaa1 + 90, 0, RR, 0)
        CenterPoint(1) = ty(xx, yy, alfaa1 + 90, 0, RR, 0)
        CenterPoint(2) = 0
        stang = WorksheetFunction.Radians(amz(alfaa2 - 90))
        endang = stang + cl1 / RR
        End If
        Set anObj = ThisDrawing.ModelSpace.AddArc(CenterPoint, RR, stang, endang)
        anObj.color = acBlue
        
If Not (S1type = "NONE") Then
        astaa = 0
        lss = S1
        ReDim points(0 To Int(lss) * 3 + 2) As Double
        points(0) = cox7
        points(1) = coy7
        points(2) = 0
        points(Int(lss) * 3 + 0) = cox4
        points(Int(lss) * 3 + 1) = coy4
        points(Int(lss) * 3 + 2) = 0
        
            amzz = Amz1
            RR = R1
            WW = 0
        For a = 1 To Int(lss) - 1
                points(a * 3 + 0) = sx(points(0), points(1), astaa, astaa + a, RR, lss, WW, amzz, S1type)
                points(a * 3 + 1) = sy(points(0), points(1), astaa, astaa + a, RR, lss, WW, amzz, S1type)
                points(a * 3 + 2) = 0
        Next
'embed the last 3 digit of azimuth
'        points(3) = Val(Format(points(3), "0.00000") + Left(Right(dms(amzz), 5), 1) + Right(dms(amzz), 3))
        Data(3) = Amz1     'amzStart
        Data(4) = sa(0, S1, RR, S1, Amz1, S1type) 'amzEnd
        Data(5) = lss      'length
        Data(7) = Abs(RR)      'length
        
        Set anObj = ThisDrawing.ModelSpace.AddPolyline(points)
        anObj.color = acGreen
        anObj.SetXData DataType, Data

End If

If Not (S2type = "NONE") Then
        astaa = 0
        lss = S2
        ReDim points(0 To Int(lss) * 3 + 2) As Double
        points(0) = cox6
        points(1) = coy6
        points(2) = 0
        points(Int(lss) * 3 + 0) = cox5
        points(Int(lss) * 3 + 1) = coy5
        points(Int(lss) * 3 + 2) = 0
        
            amzz = normal(Amz2 + 180)
            RR = -R1
            WW = 0
        For a = 1 To Int(lss) - 1
                points(a * 3 + 0) = sx(points(0), points(1), astaa, astaa + a, RR, lss, WW, amzz, S2type)
                points(a * 3 + 1) = sy(points(0), points(1), astaa, astaa + a, RR, lss, WW, amzz, S2type)
                points(a * 3 + 2) = 0
        Next
'embed the last 3 digit of azimuth
'        points(3) = Val(Format(points(3), "0.00000") + Left(Right(dms(amzz), 5), 1) + Right(dms(amzz), 3))
        Data(3) = amzz     'amzStart
        Data(4) = sa(0, S2, RR, S2, amzz, S2type) 'amzEnd
        Data(5) = lss      'length
        Data(7) = Abs(RR)      'length
        
        Set anObj = ThisDrawing.ModelSpace.AddPolyline(points)
        anObj.color = acCyan
        anObj.SetXData DataType, Data
End If

End If
End Sub
