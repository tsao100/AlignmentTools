'Create Alignment using IP method

'Data structure
Public Type NE
    Easting As Double
    Northing As Double
End Type

Public Type IPLineData
    StartNE As NE
    EndNE As NE
    StartAzimuth As Double
    EndAzimuth As Double
    length As Double
End Type
Sub DesignAnAlignment()
   CurveDataInput.show
End Sub

Sub DesignAnAlignment1()

Dim ed(0 To 1) As IPLineData
Dim Point1(0 To 2) As Double
Dim Point2(0 To 2) As Double
On Error GoTo continue
    ThisDrawing.SelectionSets("Curves").Delete
continue:
    Set sset = ThisDrawing.SelectionSets.Add("Curves")
    ThisDrawing.Utility.Prompt (Chr(13) & AL_T("prm.selectTheFirstLineThen"))
    sset.SelectOnScreen
    ThisDrawing.SendCommand ("fillet" & vbCr & "r" & vbCr & "0" & vbCr & sset & vbCr)
EleIndex = 0
For Each element In sset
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
    element.Erase
Case Else
End Select
Next

    sset.Delete
    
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

CurveDataInput.show

cox1 = ed(0).StartNE.Easting
coy1 = ed(0).StartNE.Northing
cox2 = ed(0).EndNE.Easting
coy2 = ed(0).EndNE.Northing
cox3 = ed(1).EndNE.Easting
coy3 = ed(1).EndNE.Northing
Open AL_ANSIPath(ProgramPath + "\ini\CurveDataInput.ini") For Input As #1
    Line Input #1, temp
    S1type = temp
    Line Input #1, temp
    S2type = temp
    Line Input #1, temp
    S1 = Val(temp)
    Line Input #1, temp
    R1 = Val(temp)
    Line Input #1, temp
    S2 = Val(temp)
Close #1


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
        Set anObj = ThisDrawing.ModelSpace.AddPolyline(points)
        anObj.color = acCyan

End If

End Sub
