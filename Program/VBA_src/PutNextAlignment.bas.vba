
Public Sub PutNextStraightOnEntity(TL As Double)
    Dim Object As Object
    Dim pt1 As Variant
    Dim pt2 As Variant
    Dim retCoord As Variant
    Dim PickedPoint As Variant, TransMatrix As Variant, ContextData As Variant
    Dim HasContextData As String
    
    Dim StartAzimuth As Double
    Dim StartPt As Variant
    Dim xdataType As Variant
    Dim xdataValue As Variant
    Dim appName As String
    
    Dim Point1(0 To 2) As Double
    Dim Point2(0 To 2) As Double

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
    Case "AcDbArc"
        pt1 = Object.StartPoint
        pt2 = Object.EndPoint
        If rtopr(pt1(0) - PickedPoint(0), pt1(1) - PickedPoint(1)) <= rtopr(pt2(0) - PickedPoint(0), pt2(1) - PickedPoint(1)) Then
            StartPt = pt1
            StartAzimuth = amz(WorksheetFunction.Degrees(Object.startAngle) - 90)
        Else
            StartPt = pt2
            StartAzimuth = amz(WorksheetFunction.Degrees(Object.endAngle) + 90)
        End If
    Case "AcDb2dPolyline"
        Object.GetXData appName, xdataType, xdataValue
        retCoord = Object.Coordinates
        b = LBound(retCoord)
        t = UBound(retCoord)
        
        
        Point1(0) = retCoord(b)
        Point1(1) = retCoord(b + 1)
        Point2(0) = retCoord(t - 2)
        Point2(1) = retCoord(t - 1)
        pt1 = Point1
        pt2 = Point2
        If rtopr(Point1(0) - PickedPoint(0), Point1(1) - PickedPoint(1)) <= rtopr(Point2(0) - PickedPoint(0), Point2(1) - PickedPoint(1)) Then
            StartPt = Point1
            StartAzimuth = xdataValue(3) + 180
        Else
            StartPt = Point2
            StartAzimuth = xdataValue(4)
        End If
        
    Case "AcDbPolyline"
        Object.GetXData appName, xdataType, xdataValue
        retCoord = Object.Coordinates
        b = LBound(retCoord)
        t = UBound(retCoord)
        
        
        Point1(0) = retCoord(b)
        Point1(1) = retCoord(b + 1)
        Point2(0) = retCoord(t - 1)
        Point2(1) = retCoord(t)
        pt1 = Point1
        pt2 = Point2
        If rtopr(Point1(0) - PickedPoint(0), Point1(1) - PickedPoint(1)) <= rtopr(Point2(0) - PickedPoint(0), Point2(1) - PickedPoint(1)) Then
            StartPt = Point1
            StartAzimuth = xdataValue(3) + 180
        Else
            StartPt = Point2
            StartAzimuth = xdataValue(4)
        End If
    Case Else
    End Select
    pt2(0) = tx(StartPt(0), StartPt(1), StartAzimuth, 0, TL, 0)
    pt2(1) = ty(StartPt(0), StartPt(1), StartAzimuth, 0, TL, 0)
    Set anObj = ThisDrawing.ModelSpace.AddLine(StartPt, pt2)
    anObj.color = acRed
End Sub

Public Sub PutNextCurveOnEntity(TL As Double, CurveRadius As Double)
    Dim Object As Object
    Dim pt1 As Variant
    Dim pt2 As Variant
    Dim PickedPoint As Variant, TransMatrix As Variant, ContextData As Variant
    Dim HasContextData As String
    
    Dim xdataType As Variant
    Dim xdataValue As Variant
    Dim appName As String
    
    Dim Point1(0 To 2) As Double
    Dim Point2(0 To 2) As Double
    
    Dim StartAzimuth As Double
    Dim StartPt As Variant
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
    Case "AcDbArc"
        pt1 = Object.StartPoint
        pt2 = Object.EndPoint
        If rtopr(pt1(0) - PickedPoint(0), pt1(1) - PickedPoint(1)) <= rtopr(pt2(0) - PickedPoint(0), pt2(1) - PickedPoint(1)) Then
            StartPt = pt1
            StartAzimuth = amz(WorksheetFunction.Degrees(Object.startAngle) - 90)
        Else
            StartPt = pt2
            StartAzimuth = amz(WorksheetFunction.Degrees(Object.endAngle) + 90)
        End If
    Case "AcDb2dPolyline"
        Object.GetXData appName, xdataType, xdataValue
        retCoord = Object.Coordinates
        b = LBound(retCoord)
        t = UBound(retCoord)
        
        
        Point1(0) = retCoord(b)
        Point1(1) = retCoord(b + 1)
        Point2(0) = retCoord(t - 2)
        Point2(1) = retCoord(t - 1)
        pt1 = Point1
        pt2 = Point2
        If rtopr(Point1(0) - PickedPoint(0), Point1(1) - PickedPoint(1)) <= rtopr(Point2(0) - PickedPoint(0), Point2(1) - PickedPoint(1)) Then
            StartPt = Point1
            StartAzimuth = xdataValue(3) + 180
            CurveRadius = xdataValue(6) * LeftRightByAzimuth(xdataValue(4), xdataValue(3))
        Else
            StartPt = Point2
            StartAzimuth = xdataValue(4)
            CurveRadius = xdataValue(7) * LeftRightByAzimuth(xdataValue(3), xdataValue(4))
       End If
        
    Case "AcDbPolyline"
        Object.GetXData appName, xdataType, xdataValue
        retCoord = Object.Coordinates
        b = LBound(retCoord)
        t = UBound(retCoord)
        
        
        Point1(0) = retCoord(b)
        Point1(1) = retCoord(b + 1)
        Point2(0) = retCoord(t - 1)
        Point2(1) = retCoord(t)
        pt1 = Point1
        pt2 = Point2
        If rtopr(Point1(0) - PickedPoint(0), Point1(1) - PickedPoint(1)) <= rtopr(Point2(0) - PickedPoint(0), Point2(1) - PickedPoint(1)) Then
            StartPt = Point1
            StartAzimuth = xdataValue(3) + 180
            CurveRadius = xdataValue(6) * LeftRightByAzimuth(xdataValue(4), xdataValue(3))
       Else
            StartPt = Point2
            StartAzimuth = xdataValue(4)
            CurveRadius = xdataValue(7) * LeftRightByAzimuth(xdataValue(3), xdataValue(4))
        End If
    Case Else
    End Select
    If Abs(CurveRadius) = 0 Then
        pt2(0) = tx(StartPt(0), StartPt(1), StartAzimuth, 0, TL, 0)
        pt2(1) = ty(StartPt(0), StartPt(1), StartAzimuth, 0, TL, 0)
        Set anObj = ThisDrawing.ModelSpace.AddLine(StartPt, pt2)
        anObj.color = acRed
    Else
        If CurveRadius < 0 Then
            pt2(0) = tx(StartPt(0), StartPt(1), StartAzimuth - 90, 0, -CurveRadius, 0)
            pt2(1) = ty(StartPt(0), StartPt(1), StartAzimuth - 90, 0, -CurveRadius, 0)
            pt2(2) = 0
            stang = WorksheetFunction.Radians(amz(StartAzimuth + 90))
            endang = stang + TL / (-CurveRadius)
        Else
            pt2(0) = tx(StartPt(0), StartPt(1), StartAzimuth + 90, 0, CurveRadius, 0)
            pt2(1) = ty(StartPt(0), StartPt(1), StartAzimuth + 90, 0, CurveRadius, 0)
            pt2(2) = 0
            alfaa2 = CA(0, 0, 0, StartAzimuth, CurveRadius, TL, 0)
            stang = WorksheetFunction.Radians(amz(alfaa2 - 90))
            endang = stang + TL / CurveRadius
        End If
        Set anObj = ThisDrawing.ModelSpace.AddArc(pt2, Abs(CurveRadius), stang, endang)
        anObj.color = acBlue
    End If
End Sub
