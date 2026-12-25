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
Dim ed(0 To 2) As IPLineData
Dim pt1(0 To 2) As Double
Dim pt2(0 To 2) As Double
Dim pt3(0 To 2) As Double
Dim Pt4(0 To 2) As Double
Dim Pt5(0 To 2) As Double
Dim Pt6(0 To 2) As Double
Dim Pt7(0 To 2) As Double 'ST point of TryTofit1
Dim Greenlight As Boolean
Dim Point1(0 To 2) As Double
Dim Point2(0 To 2) As Double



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



Private Sub CommandButton10_Click()
TextBox6.Value = Val(TextBox6.Value) + Val(TextBox8.Value)
Call TryTofit
End Sub

Private Sub CommandButton11_Click()
TextBox6.Value = Val(TextBox6.Value) - Val(TextBox8.Value)
Call TryTofit
End Sub

Private Sub CommandButton12_Click()
    a1 = Tan(WorksheetFunction.Radians(90 - ed(0).EndAzimuth))
    a2 = Tan(WorksheetFunction.Radians(90 - ed(1).StartAzimuth))
    X1 = ed(0).EndNE.Easting
    Y1 = ed(0).EndNE.Northing
    X2 = tx(ed(1).StartNE.Easting, ed(1).StartNE.Northing, ed(1).StartAzimuth, 0, 1, -IntervalValue)
    Y2 = ty(ed(1).StartNE.Easting, ed(1).StartNE.Northing, ed(1).StartAzimuth, 0, 1, -IntervalValue)
    
'ip1
'X = 495550.0073     Y = 2791354.9618
'ip2
'X = 495305.5983     Y = 2791221.7549
    IP1x = (Y1 - Y2 - X1 * a1 + X2 * a2) / (a2 - a1)
    IP1y = Y1 + (IP1x - X1) * a1

    a1 = Tan(WorksheetFunction.Radians(90 - ed(2).StartAzimuth))
    X1 = ed(2).StartNE.Easting
    Y1 = ed(2).StartNE.Northing
    IP2x = (Y1 - Y2 - X1 * a1 + X2 * a2) / (a2 - a1)
    IP2y = Y1 + (IP2x - X1) * a1
    
    ed(0).EndNE.Easting = IP1x
    ed(0).EndNE.Northing = IP1y
    ed(1).StartNE.Easting = IP1x
    ed(1).StartNE.Northing = IP1y
    ed(1).EndNE.Easting = IP2x
    ed(1).EndNE.Northing = IP2y
    ed(2).StartNE.Easting = IP2x
    ed(2).StartNE.Northing = IP2y
Call TryTofit
End Sub

Private Sub CommandButton13_Click()
    a1 = Tan(WorksheetFunction.Radians(90 - ed(0).EndAzimuth))
    a2 = Tan(WorksheetFunction.Radians(90 - ed(1).StartAzimuth))
    X1 = ed(0).EndNE.Easting
    Y1 = ed(0).EndNE.Northing
    X2 = tx(ed(1).StartNE.Easting, ed(1).StartNE.Northing, ed(1).StartAzimuth, 0, 1, IntervalValue)
    Y2 = ty(ed(1).StartNE.Easting, ed(1).StartNE.Northing, ed(1).StartAzimuth, 0, 1, IntervalValue)
    
    IP1x = (Y1 - Y2 - X1 * a1 + X2 * a2) / (a2 - a1)
    IP1y = Y1 + (IP1x - X1) * a1

    a1 = Tan(WorksheetFunction.Radians(90 - ed(2).StartAzimuth))
    X1 = ed(2).StartNE.Easting
    Y1 = ed(2).StartNE.Northing
    IP2x = (Y1 - Y2 - X1 * a1 + X2 * a2) / (a2 - a1)
    IP2y = Y1 + (IP2x - X1) * a1
    
    ed(0).EndNE.Easting = IP1x
    ed(0).EndNE.Northing = IP1y
    ed(1).StartNE.Easting = IP1x
    ed(1).StartNE.Northing = IP1y
    ed(1).EndNE.Easting = IP2x
    ed(1).EndNE.Northing = IP2y
    ed(2).StartNE.Easting = IP2x
    ed(2).StartNE.Northing = IP2y
Call TryTofit
End Sub

Private Sub CommandButton2_Click()
If CheckBox1.Value = True Then
    TextBox1.Value = TextBox1.Value - IntervalValue
End If
If CheckBox2.Value = True Then
    TextBox2.Value = TextBox2.Value - IntervalValue
End If
If CheckBox3.Value = True Then
    TextBox3.Value = TextBox3.Value - IntervalValue
End If
If CheckBox4.Value = True Then
    TextBox5.Value = TextBox5.Value - IntervalValue
End If
If CheckBox5.Value = True Then
    TextBox6.Value = TextBox6.Value - IntervalValue
End If
If CheckBox6.Value = True Then
    TextBox7.Value = TextBox7.Value - IntervalValue
End If
Call TryTofit
End Sub

Private Sub CommandButton3_Click()
If CheckBox1.Value = True Then
    TextBox1.Value = TextBox1.Value + IntervalValue
End If
If CheckBox2.Value = True Then
    TextBox2.Value = TextBox2.Value + IntervalValue
End If
If CheckBox3.Value = True Then
    TextBox3.Value = TextBox3.Value + IntervalValue
End If
If CheckBox4.Value = True Then
    TextBox5.Value = TextBox5.Value + IntervalValue
End If
If CheckBox5.Value = True Then
    TextBox6.Value = TextBox6.Value + IntervalValue
End If
If CheckBox6.Value = True Then
    TextBox7.Value = TextBox7.Value + IntervalValue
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
TextBox5.Value = TextBox7.Value
Call TryTofit

End Sub

Private Sub CommandButton9_Click()
TextBox7.Value = TextBox5.Value
Call TryTofit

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

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
   Dim fso
   Set fso = CreateObject("Scripting.FileSystemObject")
    ComboBox1.AddItem "NONE"
    ComboBox1.AddItem "SPIRAL"
    ComboBox1.AddItem "HALFSINE"
    ComboBox1.Text = "SPIRAL"
    ComboBox2.AddItem "NONE"
    ComboBox2.AddItem "SPIRAL"
    ComboBox2.AddItem "HALFSINE"
    ComboBox2.Text = "SPIRAL"
    ComboBox3.AddItem "NONE"
    ComboBox3.AddItem "SPIRAL"
    ComboBox3.AddItem "HALFSINE"
    ComboBox3.Text = "SPIRAL"
    ComboBox4.AddItem "NONE"
    ComboBox4.AddItem "SPIRAL"
    ComboBox4.AddItem "HALFSINE"
    ComboBox4.Text = "SPIRAL"
    
   If (fso.FileExists(ProgramPath + "\ini\ReverseCurve.ini")) Then
        Open AL_ANSIPath(ProgramPath + "\ini\ReverseCurve.ini") For Input As #1
            Line Input #1, temp
            ComboBox1.Text = temp
            Line Input #1, temp
            ComboBox2.Text = temp
            Line Input #1, temp
            ComboBox3.Text = temp
            Line Input #1, temp
            ComboBox4.Text = temp
            Line Input #1, temp
            TextBox1.Text = temp
            Line Input #1, temp
            TextBox2.Text = temp
            Line Input #1, temp
            TextBox3.Text = temp
            Line Input #1, temp
            TextBox4.Text = temp
            Line Input #1, temp
            TextBox5.Text = temp
            Line Input #1, temp
            TextBox6.Text = temp
            Line Input #1, temp
            TextBox7.Text = temp
            Line Input #1, temp
            TextBox8.Text = temp
        Close #1
   End If
   
IntervalValue = 0.1
Greenlight = False
Call GetCurve

End Sub

Private Sub UserForm_Terminate()
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\ini\ReverseCurve.ini") For Output As #1
    Print #1, ComboBox1.Text
    Print #1, ComboBox2.Text
    Print #1, ComboBox3.Text
    Print #1, ComboBox4.Text
    Print #1, TextBox1.Text
    Print #1, TextBox2.Text
    Print #1, TextBox3.Text
    Print #1, TextBox4.Text
    Print #1, TextBox5.Text
    Print #1, TextBox6.Text
    Print #1, TextBox7.Text
    Print #1, TextBox8.Text
Close #1

End Sub

Private Sub GetCurve()
Dim Point1(0 To 2) As Double
Dim Point2(0 To 2) As Double
On Error GoTo continue
    ThisDrawing.SelectionSets("Curves").Delete
continue:
    Set sset1 = ThisDrawing.SelectionSets.Add("Lines")
    ThisDrawing.Utility.Prompt (Chr(13) & AL_T("prm.selectTheFirstLineThen2"))
    sset1.SelectOnScreen
''make 2 line intersect with each other
'    LinePt1 = sset1.Item(0).EndPoint
'    LinePt2 = sset1.Item(1).EndPoint
'    pt1str = Format(LinePt1(0), "0.0000000") + "," + Format(LinePt1(1), "0.0000000")
'    pt2str = Format(LinePt2(0), "0.0000000") + "," + Format(LinePt2(1), "0.0000000")
'    ThisDrawing.SendCommand ("fillet" & vbCr & "r" & vbCr & "0" & vbCr & pt1str & vbCr & pt2str & vbCr)
    
EleIndex = 0
For Each element In sset1
Select Case (element.EntityName)
Case "AcDbLine"
    StartPoint = element.StartPoint
    EndPoint = element.EndPoint
    EleAngle1 = element.Angle
    EleLength = element.length
    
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
    
bFind = False
            If (ed(1).EndNE.Easting = ed(2).StartNE.Easting) _
            And (ed(1).EndNE.Northing = ed(2).StartNE.Northing) Then
                bFind = True
            End If
        
    If Not bFind Then
        temp = ed(2).EndNE.Easting
        ed(2).EndNE.Easting = ed(2).StartNE.Easting
        ed(2).StartNE.Easting = temp
        
        temp = ed(2).EndNE.Northing
        ed(2).EndNE.Northing = ed(2).StartNE.Northing
        ed(2).StartNE.Northing = temp
        
        temp = normal(ed(2).StartAzimuth + 180)
        ed(2).StartAzimuth = normal(ed(2).EndAzimuth + 180)
        ed(2).EndAzimuth = temp
    End If
    Call getarc
    Call getarc1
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
    
For Each element In sset
Select Case (element.EntityName)
Case "AcDbArc"
    StartPoint = element.StartPoint
    EndPoint = element.EndPoint
    CenterPoint = element.center
    EleAngle1 = element.startAngle
    EleLength = element.ArcLength
    EleRadius = element.Radius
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
   
    TextBox2.Value = element.Radius
Case Else
End Select
Next
    sset.Delete

End Sub

Sub getarc1()
On Error GoTo continue1
    ThisDrawing.SelectionSets("Curves").Delete
continue1:
    Set sset = ThisDrawing.SelectionSets.Add("Curves")
    ThisDrawing.Utility.Prompt (Chr(13) & AL_T("prm.selectTheSecondCircularCurve"))
    sset.SelectOnScreen
    
For Each element In sset
Select Case (element.EntityName)
Case "AcDbArc"
    StartPoint = element.StartPoint
    EndPoint = element.EndPoint
    CenterPoint = element.center
    EleAngle1 = element.startAngle
    EleLength = element.ArcLength
    EleRadius = element.Radius
    StartAzimuth = amz(WorksheetFunction.Degrees(EleAngle1) + 90)
    
    Pt4(0) = StartPoint(0)
    Pt4(1) = StartPoint(1)
    Pt4(2) = 0
    
    Pt5(0) = EndPoint(0)
    Pt5(1) = EndPoint(1)
    Pt5(2) = 0
    
    X2 = tx(Pt4(0), Pt4(1), StartAzimuth, 0, 1, 0)
    Y2 = ty(Pt4(0), Pt4(1), StartAzimuth, 0, 1, 0)
    
    LorR = LeftRight(Pt4(0), Pt4(1), X2, Y2, Pt5(0), Pt5(1))
    
    Pt6(0) = CX(Pt4(0), Pt4(1), 0, StartAzimuth, LorR * EleRadius, EleLength / 2, 0)
    Pt6(1) = CY(Pt4(0), Pt4(1), 0, StartAzimuth, LorR * EleRadius, EleLength / 2, 0)
    Pt6(2) = 0
   
    TextBox6.Value = element.Radius
Case Else
End Select
Next
    sset.Delete

End Sub
Sub TryTofit()
    Call TryTofit1
    Call TryTofit2
End Sub


Sub TryTofit1()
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
a1 = Amz2 - Amz1
If (a1 < 0 And Abs(a1) < 180) Or (a1 > 180) Then
    R1 = -R1
End If
a1 = Abs(a1)
If a1 > 180 Then
    a1 = 360 - Abs(Amz2 - Amz1)
End If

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

Label9.Caption = Format(CW(cox4, coy4, 0, amz3, R1, pt1(0), pt1(1)), "0.00000")
Label11.Caption = Format(CW(cox4, coy4, 0, amz3, R1, pt2(0), pt2(1)), "0.00000")
Label10.Caption = Format(CW(cox4, coy4, 0, amz3, R1, pt3(0), pt3(1)), "0.00000")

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
Pt7(0) = cox6
Pt7(1) = coy6
Pt7(2) = 0
Label12.Caption = Format(rtopr(cox6 - cox7, coy6 - coy7), "0.00000")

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
        points(3) = Val(Format(points(3), "0.00000") + Left(Right(dms(amzz), 5), 1) + Right(dms(amzz), 3))
        Set anObj = ThisDrawing.ModelSpace.AddPolyline(points)
        anObj.color = acGreen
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
        points(3) = Val(Format(points(3), "0.00000") + Left(Right(dms(amzz), 5), 1) + Right(dms(amzz), 3))
        Set anObj = ThisDrawing.ModelSpace.AddPolyline(points)
        anObj.color = acCyan

End If

End If
End Sub

Sub TryTofit2()
cox1 = ed(1).StartNE.Easting
coy1 = ed(1).StartNE.Northing
cox2 = ed(1).EndNE.Easting
coy2 = ed(1).EndNE.Northing
cox3 = ed(2).EndNE.Easting
coy3 = ed(2).EndNE.Northing
    S1type = ComboBox3.Text
    S2type = ComboBox4.Text
    S1 = TextBox5.Value
    R1 = TextBox6.Value
    S2 = TextBox7.Value


d1 = ed(1).length
d2 = ed(2).length
Amz1 = ed(1).StartAzimuth
Amz2 = ed(2).StartAzimuth
a1 = Amz2 - Amz1
If (a1 < 0 And Abs(a1) < 180) Or (a1 > 180) Then
    R1 = -R1
End If
a1 = Abs(a1)
If a1 > 180 Then
    a1 = 360 - Abs(Amz2 - Amz1)
End If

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

Label16.Caption = Format(CW(cox4, coy4, 0, amz3, R1, Pt4(0), Pt4(1)), "0.00000")
Label18.Caption = Format(CW(cox4, coy4, 0, amz3, R1, Pt5(0), Pt5(1)), "0.00000")
Label17.Caption = Format(CW(cox4, coy4, 0, amz3, R1, Pt6(0), Pt6(1)), "0.00000")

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

Label19.Caption = Format(rtopr(cox6 - cox7, coy6 - coy7), "0.00000")

Label20.Caption = Format(rtopr(cox7 - Pt7(0), coy7 - Pt7(1)), "0.00000")

If Greenlight = True Then 'Curve fit the requirement, below code will draw the curve

Point1(0) = cox1
Point1(1) = coy1
Point2(0) = cox7
Point2(1) = coy7
Set anObj = ThisDrawing.ModelSpace.AddLine(Point1, Point2)
anObj.color = acRed

Point1(0) = ed(2).EndNE.Easting
Point1(1) = ed(2).EndNE.Northing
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
        points(3) = Val(Format(points(3), "0.00000") + Left(Right(dms(amzz), 5), 1) + Right(dms(amzz), 3))
        Set anObj = ThisDrawing.ModelSpace.AddPolyline(points)
        anObj.color = acGreen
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
        points(3) = Val(Format(points(3), "0.00000") + Left(Right(dms(amzz), 5), 1) + Right(dms(amzz), 3))
        Set anObj = ThisDrawing.ModelSpace.AddPolyline(points)
        anObj.color = acCyan

End If

End If
End Sub
