



Sub SetView()



Dim mv1 As AcadPViewport
Dim mv2 As AcadPViewport
Dim mv3 As AcadPViewport

    Dim ucsobj As AcadUCS

    ThisDrawing.ActiveSpace = acPaperSpace
    
    For Each element In ThisDrawing.PaperSpace
            If element.height = "180" Then
            Set mv1 = elem
            mv1.ModelView = True
            Exit For
            End If
            If element.height = "150" Then
            Set mv2 = elem
            Exit For
            End If
            If element.height = "119" Then
            Set mv3 = elem
            Exit For
            End If
    Next


mv.Display (True)
ThisDrawing.MSpace = True
mv.UCSIconOn = True

    For Each element In ThisDrawing.UserCoordinateSystems
    If element.name = "H" Then
    Set ucsobj = element
    Exit For
    End If

    
    Next


    ThisDrawing.SendCommand "-view" & vbCr
    ThisDrawing.SendCommand "r" & vbCr
    ThisDrawing.SendCommand ucsobj.name & vbCr



ThisDrawing.ActivePViewport = mv
ThisDrawing.Regen acActiveViewport




End Sub

Sub Example_Highlight()
    ' This example creates several objects in model space.
    ' It then iterates through model space, highlights each
    ' object, and displays its Entity Name.
    
    ' Create a Ray object in model space
    Dim rayObj As AcadRay
    Dim basePoint(0 To 2) As Double
    Dim SecondPoint(0 To 2) As Double
    basePoint(0) = 3#: basePoint(1) = 3#: basePoint(2) = 0#
    SecondPoint(0) = 1#: SecondPoint(1) = 3#: SecondPoint(2) = 0#
    Set rayObj = ThisDrawing.ModelSpace.AddRay(basePoint, SecondPoint)
    
    ' Create a polyline object in model space
    Dim plineObj As AcadLWPolyline
    Dim points(0 To 5) As Double
    points(0) = 3: points(1) = 7
    points(2) = 9: points(3) = 2
    points(4) = 3: points(5) = 5
    Set plineObj = ThisDrawing.ModelSpace.AddLightWeightPolyline(points)
    plineObj.Closed = True

    ' Create a line object in model space
    Dim lineObj As AcadLine
    Dim StartPoint(0 To 2) As Double
    Dim EndPoint(0 To 2) As Double
    StartPoint(0) = 0: StartPoint(1) = 0: StartPoint(2) = 0
    EndPoint(0) = 2: EndPoint(1) = 2: EndPoint(2) = 0
    Set lineObj = ThisDrawing.ModelSpace.AddLine(StartPoint, EndPoint)
    
    ' Create a circle object in model space
    Dim circObj As AcadCircle
    Dim centerPt(0 To 2) As Double
    Dim Radius As Double
    centerPt(0) = 20: centerPt(1) = 30: centerPt(2) = 0
    Radius = 3
    Set circObj = ThisDrawing.ModelSpace.AddCircle(centerPt, Radius)

    ' Create an ellipse object in model space
    Dim ellObj As AcadEllipse
    Dim majAxis(0 To 2) As Double
    Dim center(0 To 2) As Double
    Dim radRatio As Double
    center(0) = 5#: center(1) = 5#: center(2) = 0#
    majAxis(0) = 10: majAxis(1) = 20#: majAxis(2) = 0#
    radRatio = 0.3
    Set ellObj = ThisDrawing.ModelSpace.AddEllipse(center, majAxis, radRatio)

    ZoomAll
    
    ' Iterate through the model space collection and
    ' highlight each object.
    
    Dim entName As String
    Dim entry As AcadEntity
    For Each entry In ThisDrawing.ModelSpace
        entName = entry.ObjectName
        entry.Highlight (True)
'        DoEvents
'        MsgBox "The name of this object is " & entName, vbInformation, "Highlight Example"
'        entry.Highlight (False)
'        DoEvents
    Next
End Sub
