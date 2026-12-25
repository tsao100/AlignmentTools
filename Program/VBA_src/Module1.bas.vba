Sub SetXdata_Example()
    Dim anObj As AcadLine
    ' Initialize anObj variable to any object that supports
    ' setxdata method.  This example creates a line for that
    ' purpose
    Dim StartPt(0 To 2) As Double, endpt(0 To 2) As Double
    StartPt(0) = 0#: StartPt(1) = 0#: StartPt(2) = 0#
    endpt(0) = 5#: endpt(1) = 5#: endpt(2) = 0#
    Set anObj = ThisDrawing.ModelSpace.AddLine(StartPt, endpt)

    Dim DataType(0 To 9) As Integer
    Dim Data(0 To 9) As Variant
    Dim reals3(0 To 2) As Double
    Dim worldPos(0 To 2) As Double
    ' Initialize all the xdata value. Note that first data in the list should be
    ' application name and first datatype code should be 1001
    DataType(0) = 1001: Data(0) = "Test_Application"
    DataType(1) = 1000: Data(1) = "This is a test for xdata"

    DataType(2) = 1003: Data(2) = "0"               ' layer
    DataType(3) = 1040: Data(3) = 1.23479137438413E+40          ' real
    DataType(4) = 1041: Data(4) = 1237324938            ' distance
    DataType(5) = 1070: Data(5) = 32767                 ' 16 bit Integer
    DataType(6) = 1071: Data(6) = 32767                 ' 32 bit Integer
    DataType(7) = 1042: Data(7) = 10                ' scaleFactor

reals3(0) = -2.95: reals3(1) = 100: reals3(2) = -20
    DataType(8) = 1010: Data(8) = reals3                ' real
    worldPos(0) = 4: worldPos(1) = 100: worldPos(2) = 2.798989
    DataType(9) = 1011: Data(9) = worldPos          ' world space position
    ' The following code attaches xdata to an object
    anObj.SetXData DataType, Data
End Sub

Sub SetXdataToEntity()
    Dim anObj As AcadLine
    ' Initialize anObj variable to any object that supports
    ' setxdata method.  This example creates a line for that
    ' purpose
    Dim StartPt(0 To 2) As Double, endpt(0 To 2) As Double
    StartPt(0) = 0#: StartPt(1) = 0#: StartPt(2) = 0#
    endpt(0) = 5#: endpt(1) = 5#: endpt(2) = 0#
    Set anObj = ThisDrawing.ModelSpace.AddLine(StartPt, endpt)

    Dim DataType(0 To 1) As Integer
    Dim Data(0 To 1) As Variant
    ' Initialize all the xdata value. Note that first data in the list should be
    ' application name and first datatype code should be 1001
    DataType(0) = 1001: Data(0) = "Track"
    DataType(1) = 1000: Data(1) = "Y06DH.ALD"

    ' The following code attaches xdata to an object
    anObj.SetXData DataType, Data
End Sub

Sub GetXData_Example()
    Dim sset As AcadSelectionSet
        Dim anObj As AcadLine    ' Initialize this variable to any object that support
                ' getXData method
    Dim xdataType As Variant, xdataValue As Variant
    Dim appName As String
    Dim GroupCode(0 To 4) As Integer
    Dim dataValue(0 To 4) As Variant
    Set sset = ThisDrawing.SelectionSets.Add("ArcsCirclesEllipses")
    'Setup Selection Set Filter
    GroupCode(0) = -4
    dataValue(0) = "<or"
    GroupCode(1) = 0
    dataValue(1) = "Arc"
    GroupCode(2) = 0
    dataValue(2) = "Circle"
    GroupCode(3) = 0
    dataValue(3) = "Line"
    GroupCode(4) = -4
    dataValue(4) = "or>"
    sset.SelectOnScreen GroupCode, dataValue
    For Each element In sset
    ' The following code retrieves all the xdata of attached on an object
'     element.GetXData appName, xdataType, xdataValue
'    appName = "Test_Application"
    element.GetXData appName, xdataType, xdataValue

' The following code shows how to retrive information from XData
    Dim lbnd As Integer, ubnd As Integer
    Dim i As Integer
    Dim arrayData As Variant
    Dim resultString As String
    If VarType(xdataType) > vbNull Then
        lbnd = LBound(xdataType)
        ubnd = UBound(xdataType)
        For i = lbnd To ubnd
            If (xdataType(i) = 1010) Or (xdataType(i) = 1011) Or (xdataType(i) = 1012) Or (xdataType(i) = 1013) Then
                            arrayData = xdataValue(i)
                            resultString = "XData Type: " & xdataType(i) & "  Xdata Value: " & arrayData(0) & "," & arrayData(1) & "," & arrayData(2)
            Else
                            resultString = "XData Type: " & xdataType(i) & "  Xdata Value: " & xdataValue(i)
            
            End If
        Next
    End If
Next
MsgBox resultString
End Sub

Sub calstrlen()
    Dim GroupCode(0 To 4) As Integer
    Dim dataValue(0 To 4) As Variant
    Dim insPoint(0 To 2) As Double
    Dim EndPoint1(0 To 2) As Double
    Dim EndPoint2(0 To 2) As Double
    Dim retCoord As Variant
    Dim StartPoint As Variant
    Dim EndPoint As Variant
    Dim totallength As Double
    Set sset = ThisDrawing.SelectionSets.Add("curves1")
    'Setup Selection Set Filter
'    GroupCode(0) = -4
'    DataValue(0) = "<or"
'    GroupCode(1) = 0
'    DataValue(1) = "Arc"
'    GroupCode(2) = 0
'    DataValue(2) = "Circle"
'    GroupCode(3) = 0
'    DataValue(3) = "PolyLine"
'    GroupCode(4) = -4
'    DataValue(4) = "or>"
    sset.SelectOnScreen
'    GroupCode , DataValue

ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")

Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\co.txt") For Output As #1
totallength = 0
For Each element In sset
Select Case (element.EntityName)
Case "AcDbPolyline"
    retCoord = element.Coordinates
    b = LBound(retCoord)
    f = Int((UBound(retCoord) - LBound(retCoord) - 3) / 4)
    curlen = 0
    For a = 0 To (UBound(retCoord) - LBound(retCoord) - 3) / 2
        insPoint(0) = (retCoord(b + a * 2 + 2) + retCoord(b + a * 2)) / 2
        insPoint(1) = (retCoord(b + a * 2 + 3) + retCoord(b + a * 2 + 1)) / 2
        insPoint(2) = 0
        d = rtopr(retCoord(b + a * 2 + 2) - retCoord(b + a * 2), retCoord(b + a * 2 + 3) - retCoord(b + a * 2 + 1))
        e = rtopa(retCoord(b + a * 2 + 2) - retCoord(b + a * 2), retCoord(b + a * 2 + 3) - retCoord(b + a * 2 + 1))
        If element.GetBulge(a) <> 0 Then
            c = Abs(element.GetBulge(a))
            theta = 2 * WorksheetFunction.PI() - 4 * WorksheetFunction.Atan2(c, 1)
            R = d / (2 * Sin(theta / 2))
            curlen = curlen + R * theta
        Else
            curlen = curlen + d
        End If
    Next
        insPoint(0) = (retCoord(b + f * 2 + 2) + retCoord(b + f * 2)) / 2
        insPoint(1) = (retCoord(b + f * 2 + 3) + retCoord(b + f * 2 + 1)) / 2
        insPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(curlen, "0.00000"), insPoint, 0.6)
        totallength = totallength + curlen
        anObj.Rotate insPoint, e / 180 * WorksheetFunction.PI()
    Print #1, Format(curlen, "0.00000") + Chr(9) + Chr(9) + "S"
Case "AcDb2dPolyline"
    retCoord = element.Coordinates
    b = LBound(retCoord)
    f = Int((UBound(retCoord) - LBound(retCoord) - 5) / 6)
    curlen = 0
    For a = 0 To (UBound(retCoord) - LBound(retCoord) - 5) / 3
        insPoint(0) = (retCoord(b + a * 3 + 3) + retCoord(b + a * 3)) / 2
        insPoint(1) = (retCoord(b + a * 3 + 4) + retCoord(b + a * 3 + 1)) / 2
        insPoint(2) = 0
        d = rtopr(retCoord(b + a * 3 + 3) - retCoord(b + a * 3), retCoord(b + a * 3 + 4) - retCoord(b + a * 3 + 1))
        e = rtopa(retCoord(b + a * 3 + 3) - retCoord(b + a * 3), retCoord(b + a * 3 + 4) - retCoord(b + a * 3 + 1))
        If element.GetBulge(a) <> 0 Then
            c = Abs(element.GetBulge(a))
            theta = 2 * WorksheetFunction.PI() - 4 * WorksheetFunction.Atan2(c, 1)
            R = d / (2 * Sin(theta / 2))
            curlen = curlen + R * theta
        Else
            curlen = curlen + d
        End If
    Next
        insPoint(0) = (retCoord(b + f * 3 + 3) + retCoord(b + f * 3)) / 2
        insPoint(1) = (retCoord(b + f * 3 + 4) + retCoord(b + f * 3 + 1)) / 2
        insPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(curlen, "0.00000"), insPoint, 0.6)
        totallength = totallength + curlen
        anObj.Rotate insPoint, e / 180 * WorksheetFunction.PI()
    Print #1, Format(curlen, "0.00000") + Chr(9) + Chr(9) + "S"
Case "AcDbLine"
    StartPoint = element.StartPoint
    EndPoint = element.EndPoint
    curlen = rtopr(EndPoint(0) - StartPoint(0), EndPoint(1) - StartPoint(1))
    e = rtopa(EndPoint(0) - StartPoint(0), EndPoint(1) - StartPoint(1))
    insPoint(0) = (EndPoint(0) + StartPoint(0)) / 2
    insPoint(1) = (EndPoint(1) + StartPoint(1)) / 2
    insPoint(2) = 0
    Set anObj = ThisDrawing.ModelSpace.AddText(Format(curlen, "0.000"), insPoint, 0.6)
    totallength = totallength + curlen
    anObj.Rotate insPoint, e / 180 * WorksheetFunction.PI()
    Print #1, Format(curlen, "0.000") + Chr(9) + Chr(9) + "T"
Case "AcDbArc"
    StartPoint = element.StartPoint
    EndPoint = element.EndPoint
    If element.endAngle - element.startAngle > 0 Then
        curlen = element.Radius * (element.endAngle - element.startAngle)
    Else
        curlen = element.Radius * (element.endAngle - element.startAngle + 2 * WorksheetFunction.PI())
    End If
    insPoint(0) = (EndPoint(0) + StartPoint(0)) / 2
    insPoint(1) = (EndPoint(1) + StartPoint(1)) / 2
    insPoint(2) = 0
    e = rtopa(StartPoint(0) - EndPoint(0), StartPoint(1) - EndPoint(1))
    Set anObj = ThisDrawing.ModelSpace.AddText(Format(curlen, "0.000"), insPoint, 0.6)
    Set anObj = ThisDrawing.ModelSpace.AddText("R=" + Format(element.Radius, "0.000m"), insPoint, 0.6)
        totallength = totallength + curlen
    anObj.Rotate insPoint, e / 180 * WorksheetFunction.PI()
        Print #1, Format(curlen, "0.000") + Chr(9) + Format(element.Radius, "0.000") + Chr(9) + "C"
Case Else
End Select
Next
sset.Delete
MsgBox totallength

Close #1
End Sub

Sub ChangeLineColor()
    Set sset = ThisDrawing.SelectionSets.Add("Curves")
    sset.SelectOnScreen
For Each element In sset
Select Case (element.EntityName)
Case "AcDbPolyline"
    element.color = acCyan
Case "AcDb2dPolyline"
    element.color = acMagenta
Case "AcDbLine"
    element.color = acRed
Case "AcDbArc"
    element.color = acBlue
Case Else
End Select
Next
    sset.Delete
End Sub

Sub getatt()
On Error GoTo continue
    ThisDrawing.SelectionSets.Item("Blocks").Delete
continue:
    Set sset = ThisDrawing.SelectionSets.Add("Blocks")
    Dim attribs As Variant
    Dim i As Integer
    sset.SelectOnScreen
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\co.txt") For Output As #1
For Each element In sset
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
    Properties = element.GetDynamicBlockProperties
    attribs = element.GetAttributes
    temptext = ""
    For i = LBound(attribs) To UBound(attribs)
        temptext = temptext + Format(i, "a000") + attribs(i).TextString + " " + attribs(i).TagString + Chr(13) + Chr(10)
    Next
    For i = LBound(Properties) To UBound(Properties)
        temptext = temptext + Format(i, "p000") + Properties(i).PropertyName + Chr(13) + Chr(10)
    Next

    If temptext <> "" Then
    Print #1, temptext
    End If
    Case Else
    End Select
Next
Close #1
End Sub


Sub testsomething()
    MsgBox ThisDrawing.ActiveLayout.CanonicalMediaName
End Sub

Sub DwgNo()
drawingNumber.show
End Sub

Sub DwgCheck()
    DwgCheckForm.show
End Sub

Sub cutdwgframe()
CutFrame.show
End Sub

Sub checklayer()
UserForm4.show
End Sub

Sub DesignAnAlignmentByTL()
CreateAlignmentCurve.show
End Sub
Sub exchangeside()
Dim attref As AcadAttributeReference
Dim attribs As Variant
    Set sset = ThisDrawing.SelectionSets.Add("Curves")
    sset.SelectOnScreen
For Each element In sset
attribs = element.GetAttributes
' (4) (5) (7) (8) <--------staion
' (2) (3) (4) (5) <--------mainline
''            Set attref = attribs(1)
''           If attref.TextString = 1 Then
''                attref.TextString = 2
''           Else
''                attref.TextString = 1
''           End If
           
           
''DUBAI DEPOT
            Set attref = attribs(4)
           tempstr1 = attref.TextString
            Set attref = attribs(5)
           tempstr2 = attref.TextString
            Set attref = attribs(7)
           tempstr3 = attref.TextString
            Set attref = attribs(8)
           tempstr4 = attref.TextString

            Set attref = attribs(4)
           attref.TextString = tempstr3
            Set attref = attribs(5)
           attref.TextString = tempstr4
            Set attref = attribs(7)
           attref.TextString = tempstr1
            Set attref = attribs(8)
           attref.TextString = tempstr2

''DUBAI MAINLINE
''            Set attref = attribs(2)
''           tempstr1 = attref.TextString
''            Set attref = attribs(3)
''           tempstr2 = attref.TextString
''            Set attref = attribs(4)
''           tempstr3 = attref.TextString
''            Set attref = attribs(5)
''           tempstr4 = attref.TextString
''
''            Set attref = attribs(2)
''           attref.TextString = tempstr3
''            Set attref = attribs(3)
''           attref.TextString = tempstr4
''            Set attref = attribs(4)
''           attref.TextString = tempstr1
''            Set attref = attribs(5)
''           attref.TextString = tempstr2
''
           
           
           
           
Next
sset.Delete
End Sub

Sub replaceblock()
Dim attref As AcadAttributeReference
Dim attref1 As AcadAttributeReference
Dim attribs As Variant
Dim attribs1 As Variant
Dim pt As Variant
For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        Select Case (element.name)
        Case "IP1", "IP2"
            insangle = element.Rotation
            p2 = element.InsertionPoint
            xscale = element.XScaleFactor
        Set anObj = ThisDrawing.PaperSpace.InsertBlock(p2, element.name, xscale, xscale, insangle)
        attribs = anObj.GetAttributes
        attribs1 = element.GetAttributes
            Set attref = attribs(0)
            Set attref1 = attribs1(0)
           attref.TextString = attref1.TextString
            Set attref = attribs(1)
            Set attref1 = attribs1(1)
           attref.TextString = attref1.TextString
            Set attref = attribs(2)
            Set attref1 = attribs1(2)
           attref.TextString = attref1.TextString
           element.Erase
           anObj.ZScaleFactor = xscale
        Case "MAINPT1", "MAINPT2"
            insangle = element.Rotation
            p2 = element.InsertionPoint
            xscale = element.XScaleFactor
        Set anObj = ThisDrawing.PaperSpace.InsertBlock(p2, element.name, xscale, xscale, insangle)
        attribs = anObj.GetAttributes
        attribs1 = element.GetAttributes
        For a = 0 To 8
            Set attref = attribs(a)
            Set attref1 = attribs1(a)
           attref.TextString = attref1.TextString
        Next
           element.Erase
           anObj.ZScaleFactor = xscale
        Case Else
        End Select
    Case Else
    End Select
Next
End Sub

Sub replacezero()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant
For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        Select Case (element.name)
        Case "MAINPT1", "MAINPT2"
        attribs = element.GetAttributes
            Set attref = attribs(0)
            If Mid(attref.TextString, 15, 1) = " " Then
           attref.TextString = Mid(attref.TextString, 1, 14) + "0" + Mid(attref.TextString, 16, 1)
            End If
        Case Else
        End Select
    Case Else
    End Select
Next
End Sub

Sub CHLAYER2NUM()
For Each element In ThisDrawing.Layers
Select Case (element.name)
Case "CH"
    element.name = "7"
Case "RTEXT"
    element.name = "8"
Case Else
End Select
Next
End Sub

Sub CHtextfacter()
    Set sset = ThisDrawing.SelectionSets.Add("ArcsCirclesEllipses")
    sset.SelectOnScreen
For Each element In sset
    element.ScaleFactor = 0.75
    element.StyleName = "ROMANS"
Next
End Sub

Sub thisdwgcheck()
    Dim gpCode(0) As Integer
    Dim dataValue(0) As Variant
    Dim lowerLeft As Variant
    gpCode(0) = 8
    dataValue(0) = "0"
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\result.txt") For Output As #1
    
'Check layer 0
        
        tempstr = ""
        On Error GoTo continue
        ThisDrawing.SelectionSets.Item("Layer0").Delete
continue:
        Set sset = ThisDrawing.SelectionSets.Add("Layer0")
        sset.Select acSelectionSetAll, , , gpCode, dataValue
        If sset.Count = 1 Then
        If sset.Item(0).EntityName = "AcDbViewport" Then
        Else
         tempstr = tempstr + AL_T("txt.layer0ContainsEntities") + Format(sset.Count, "0") + Chr(13) + Chr(10)
        End If
        Else
        If sset.Count > 1 Then
         tempstr = tempstr + AL_T("txt.layer0ContainsEntities") + Format(sset.Count, "0") + Chr(13) + Chr(10)
        End If
        End If
        
        
'Check layer names
    For Each Item In ThisDrawing.Layers
        If Not IsNumeric(Item.name) Then
         tempstr = tempstr + AL_T("txt.layerName") + Item.name + AL_T("txt.isNotNumeric") + Chr(13) + Chr(10)
        End If
        
            Select Case (Item.color)
            Case 0, 1, 2, 3, 4, 5, 11, 7
            Case Else
                tempstr = tempstr + AL_T("txt.color") + Format(Item.color, "0") + AL_T("txt.isNotAllowedLayerName") + Item.name + ")" + Chr(13) + Chr(10)
            End Select
'            If Item.color = 9 Then Item.color = 251
            
    Next
    
'Check inside blocks
    For Each Item In ThisDrawing.Blocks
        For Each elem In Item
            Select Case (elem.color)
            Case 0, 1, 2, 3, 4, 5, 11, 7, 251, 252, 253, 254, 255, 256
            Case Else
                tempstr = tempstr + AL_T("txt.colorInBlock") + Format(elem.color, "0") + AL_T("txt.isNotAllowed") + Item.name + "/" + elem.EntityName + Chr(13) + Chr(10)
            End Select
            
            Select Case UCase(elem.Linetype)
            Case "CONTINUOUS", "DASHED", "DASHEDX2", "DASHDOT", "HIDDEN", "DIVIDE", "CENTER", "BYLAYER", "BYBLOCK", "DOT"
            Case Else
                tempstr = tempstr + AL_T("txt.linetypeInBlock") + elem.Linetype + AL_T("txt.isNotAllowed") + Item.name + "/" + elem.EntityName + Chr(13) + Chr(10)
            End Select
'            If elem.Linetype = "dot" Then elem.Linetype = "DIVIDE"
            
'            If elem.color = 92 Then elem.color = 4
'            If elem.color = 220 Then elem.color = 1
'            If elem.color = 6 Then elem.color = 4
        Next
    Next
'Check linetypes
    For Each Item In ThisDrawing.Linetypes
        Select Case UCase(Item.name)
        Case "CONTINUOUS", "DOT", "DASHED", "DASHEDX2", "DASHDOT", "HIDDEN", "DIVIDE", "CENTER", "BYLAYER", "BYBLOCK"
'        Case "( Center )"
        Case Else
         tempstr = tempstr + AL_T("txt.linetype") + Item.name + AL_T("txt.isNotAllowed2") + Chr(13) + Chr(10)
'         Item.Delete
'            Set Linetype1 = Item
'            Linetype1.name = "DOT"
        End Select
    Next
    
'Check fonts
    For Each Item In ThisDrawing.TextStyles
        Select Case UCase(Item.BigFontFile)
        Case "DAYUMP.SHX", ""
        Case Else
         tempstr = tempstr + AL_T("txt.font") + Item.BigFontFile + AL_T("txt.isNotAllowed2") + Chr(13) + Chr(10)
        End Select
    Next
    For Each Item In ThisDrawing.TextStyles
'        If Mid(UCase(Item.fontFile), 1, 5) = "ARIAL" Then
'            Set textStyle1 = Item
'            textStyle1.fontFile = "arial.ttf"
'        End If
        Select Case UCase(Item.fontFile)
        Case "ARIAL.TTF", "ROMANS.SHX", "THROMANS.SHX", "ROMANS"
        Case Else
         tempstr = tempstr + AL_T("txt.font") + Item.fontFile + AL_T("txt.isNotAllowed2") + Chr(13) + Chr(10)
        End Select
    Next
    
 'Check text width factors inside blocks
'    For Each obj In ThisDrawing.Blocks
'        For Each Item In obj
'            Select Case (Item.ObjectName)
'            Case "AcDbText"
'                If Item.ScaleFactor <> 0.75 Then
'                    tempstr = tempstr + "Text width factor in block (" + Format(Item.ScaleFactor, "0.00") + ") is not allowed" + Item.EntityName + Chr(13) + Chr(10)
'                End If
'            Case Else
'            End Select
'        Next
'    Next
    
'Check whether the color and linetype of entities are BYLAYER
    For Each Item In ThisDrawing.ModelSpace
            Select Case (Item.color)
            Case 0, 1, 2, 3, 4, 5, 11, 7, 251, 252, 253, 254, 255
            Case Else
                tempstr = tempstr + AL_T("txt.modelspaceColor") + Format(Item.color, "0") + AL_T("txt.isNotAllowed2") + Item.EntityName + Chr(13) + Chr(10)
            End Select
            
            Select Case (Item.Linetype)
            Case "BYLAYER"
                tempstr = tempstr + AL_T("txt.modelspaceLinetype") + Item.Linetype + AL_T("txt.isNotAllowed2") + Item.EntityName + Chr(13) + Chr(10)
            End Select
            
            Select Case (Item.EntityName)
            Case "AcDbText"
                If Item.ScaleFactor <> 0.75 Then
                 tempstr = tempstr + AL_T("txt.modelspaceWidthFactor") + Format(Item.ScaleFactor, "0.00") + AL_T("txt.isNotAllowed2") + Item.EntityName + Chr(13) + Chr(10)
               End If
            Case Else
            End Select
            
            Select Case (Item.Linetype)
            Case "BYLAYER"
                tempstr = tempstr + AL_T("txt.modelspaceLinetype") + Item.Linetype + AL_T("txt.isNotAllowed2") + Item.EntityName + Chr(13) + Chr(10)
            End Select

    Next
    For Each Item In ThisDrawing.PaperSpace
    Select Case Item.EntityName
    Case "AcDbViewport"
    Case Else
            Select Case (Item.color)
            Case 0, 1, 2, 3, 4, 5, 11, 7
            Case Else
                tempstr = tempstr + AL_T("txt.paperspaceColor") + Format(Item.color, "0") + AL_T("txt.isNotAllowed2") + Item.EntityName + Chr(13) + Chr(10)
            End Select
            
            Select Case (Item.EntityName)
            Case "AcDbText"
                If Item.ScaleFactor <> 0.75 Then
                 tempstr = tempstr + AL_T("txt.paperspaceWidthFactor") + Format(Item.ScaleFactor, "0.00") + AL_T("txt.isNotAllowed2") + Item.EntityName + Chr(13) + Chr(10)
               End If
            Case Else
            End Select
            
            Select Case (Item.Linetype)
            Case "BYLAYER"
                tempstr = tempstr + AL_T("txt.paperspaceLinetype") + Item.Linetype + AL_T("txt.isNotAllowed2") + Item.EntityName + Chr(13) + Chr(10)
            End Select
    End Select
    Next
    
'Output the result
        If tempstr = "" Then
            Print #1, ThisDrawing.name + Chr(9) + "Ok."
        Else
            Print #1, ThisDrawing.name + Chr(9) + tempstr
        End If
        
    Set sset = Nothing
Close #1
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
Shell "notepad " + ProgramPath + "\AlignmentTools\Output\result.txt", vbNormalFocus
'Kill  ProgramPath+"\AlignmentTools\Output\result.txt"
End Sub

Sub markNE()
    Dim StartPoint(0 To 2) As Double

THeight = 1.25
p1 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.point"))
        
        
        StartPoint(0) = p1(0) + 0.6
        StartPoint(1) = p1(1) - 0.6
        StartPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText("E " + Format(p1(0), "0"), StartPoint, THeight)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Rotate StartPoint, WorksheetFunction.PI() / 2 * 3
        anObj.Layer = "13"

        StartPoint(0) = p1(0) + 0.6
        StartPoint(1) = p1(1) + 0.6
        StartPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText("N " + Format(p1(1), "0"), StartPoint, THeight)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Layer = "13"

End Sub

Sub markEL()
On Error GoTo continue
    ThisDrawing.SelectionSets.Item("ELGridLines").Delete
continue:
    Set sset = ThisDrawing.SelectionSets.Add("ELGridLines")
    Dim attribs As Variant
    Dim i As Integer
    sset.SelectOnScreen
    Dim element As AcadLine
    Dim pt1 As Variant
    Dim pt2 As Variant
    Dim pt3 As Variant
    THeight = 1.75
For Each element In sset
    pt1 = element.StartPoint
    pt2 = element.EndPoint
    
    If pt1(1) > pt2(1) Then
        pt3 = pt1
    Else
        pt3 = pt2
    End If
    
    If sset.Count = 1 Then
        pt2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
        pt1(0) = pt2(0) - 1
    Else
        pt1(0) = pt1(0) - 1
    End If
    pt1(1) = 28.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(pt3(1) / 2.5, "0.000"), pt1, THeight)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Rotate pt1, WorksheetFunction.PI() / 2
        anObj.Layer = element.Layer
Next

ThisDrawing.SelectionSets.Item("ELGridLines").Delete
End Sub

Sub markELCH()
On Error GoTo continue
    ThisDrawing.SelectionSets.Item("ELGridLines").Delete
continue:
    Set sset = ThisDrawing.SelectionSets.Add("ELGridLines")
    Dim attribs As Variant
    Dim i As Integer
    sset.SelectOnScreen
    Dim element As AcadLine
    Dim pt1 As Variant
    Dim pt2 As Variant
    Dim pt3 As Variant
    THeight = 1.75
For Each element In sset
    pt1 = element.StartPoint
    pt2 = element.EndPoint
    
    If pt1(1) > pt2(1) Then
        pt3 = pt1
    Else
        pt3 = pt2
    End If
    
    If sset.Count = 1 Then
        pt2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
        pt1(0) = pt2(0) - 1
    Else
        pt1(0) = pt1(0) - 1
    End If
    pt1(1) = 28.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(pt3(1) / 2.5, "0.000"), pt1, THeight)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Rotate pt1, WorksheetFunction.PI() / 2
        anObj.Layer = element.Layer
    pt1(1) = 4.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(pt3(0), "0+000.000"), pt1, THeight)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Rotate pt1, WorksheetFunction.PI() / 2
        anObj.Layer = element.Layer
Next

ThisDrawing.SelectionSets.Item("ELGridLines").Delete
End Sub

Sub markCH()
On Error GoTo continue
    ThisDrawing.SelectionSets.Item("ELGridLines").Delete
continue:
    Set sset = ThisDrawing.SelectionSets.Add("ELGridLines")
    Dim attribs As Variant
    Dim i As Integer
    sset.SelectOnScreen
    Dim element As AcadLine
    Dim pt1 As Variant
    Dim pt2 As Variant
    Dim pt3 As Variant
    THeight = 1.75
For Each element In sset
    pt1 = element.StartPoint
    pt2 = element.EndPoint
    
    If pt1(1) > pt2(1) Then
        pt3 = pt1
    Else
        pt3 = pt2
    End If
    
    If sset.Count = 1 Then
        pt2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
        pt1(0) = pt2(0) - 1
    Else
        pt1(0) = pt1(0) - 1
    End If
    pt1(1) = 4.75
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(pt3(0), "0+000.000"), pt1, THeight)
        anObj.color = acYellow
        anObj.ScaleFactor = 0.75
        anObj.Rotate pt1, WorksheetFunction.PI() / 2
        anObj.Layer = element.Layer
Next

ThisDrawing.SelectionSets.Item("ELGridLines").Delete
End Sub

Sub replacetext()
For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbText"
        If element.TextString = "INIFINITY" Then
            element.TextString = "INFINITY"
        End If
    Case Else
    End Select
Next
End Sub

Sub fixbylayer()
    Dim fgpCode(0 To 10) As Integer
    Dim fdataValue(0 To 10) As Variant
    fgpCode(0) = -4
    fgpCode(1) = 6
    fgpCode(2) = 6
    fgpCode(3) = 62
    fgpCode(4) = -4
    fgpCode(5) = -4
    fgpCode(6) = -4
    fgpCode(7) = 0
    fgpCode(8) = 69
    fgpCode(9) = -4
    fgpCode(10) = -4
    fdataValue(0) = "<OR"
    fdataValue(1) = "BYLAYER"
    fdataValue(2) = "BYBLOCK"
    fdataValue(3) = 256
    fdataValue(4) = "OR>"
    fdataValue(5) = "<NOT"
    fdataValue(6) = "<AND"
    fdataValue(7) = "VIEWPORT"
    fdataValue(8) = 1
    fdataValue(9) = "AND>"
    fdataValue(10) = "NOT>"
    On Error GoTo continue
    ThisDrawing.SelectionSets.Item("Layer0").Delete
continue:
        Set sset = ThisDrawing.SelectionSets.Add("Layer0")
        sset.Select acSelectionSetAll, , , fgpCode, fdataValue
        For Each element In sset
        
        Select Case (element.color)
        Case 0, 255, 256
            element.color = ThisDrawing.Layers.Item(element.Layer).color
        Case Else
        End Select
        
        Select Case (element.Linetype)
        Case "BYLAYER", "BYBLOCK"
            element.Linetype = ThisDrawing.Layers.Item(element.Layer).Linetype
        Case Else
        End Select
       
        Next
        Set sset = Nothing
End Sub

Sub addzerotoNE()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant

For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "MAINPT1" Or element.name = "MAINPT2" Then
        

            attribs = element.GetAttributes
            
           
            Set attref = attribs(1)
           attref.TextString = Format(Val(attref.TextString), "0.00000")
            Set attref = attribs(2)
           attref.TextString = Format(Val(attref.TextString), "0.00000")
        End If
    Case Else
    End Select
Next
End Sub

Sub add02NE()
On Error GoTo continue
    ThisDrawing.SelectionSets.Item("ELGridLines").Delete
continue:
    Set sset = ThisDrawing.SelectionSets.Add("ELGridLines")
        sset.SelectOnScreen
For Each element In sset
    Select Case (element.EntityName)
    Case "AcDbText"
        If IsNumeric(element.TextString) Then
           element.TextString = Format(Val(element.TextString), "0.00000")
        End If
    Case Else
    End Select
Next
End Sub

Sub ellvcmo4()

    For Each Item In ThisDrawing.ModelSpace
    Select Case Item.EntityName
    Case "AcDbText"
            Select Case (Mid(Item.TextString, 1, 3))
            Case "EL="
                Item.TextString = "EL=" + Format(Val(Mid(Item.TextString, 4)), "0.0000")
            Case "LVC"
                Item.TextString = "LVC=" + Format(Val(Mid(Item.TextString, 5)), "0.0000")
            Case "Mo="
                Item.TextString = "Mo=" + Format(Val(Mid(Item.TextString, 4)), "0.0000")
            Case Else
            End Select
    Case Else
            
    End Select
    Next

End Sub

  Sub GetImportFileName2()
      Dim FileNames As Variant
      Dim msg As String
      Dim i As Integer
      FileNames = Excel.Application.GetOpenFileName("AutoCAD Files (*.dwg), *.dwg", MultiSelect:=True)
      If IsArray(FileNames) Then
          msg = "You selected:" & vbNewLine
          For i = LBound(FileNames) To UBound(FileNames)
              msg = msg & FileNames(i) & vbNewLine
          Next i
          MsgBox msg
      Else
          MsgBox "No files were selected."
      End If
  End Sub
  
  Sub test()
      For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbText"
'        If element.TextString = "Dereck Shih" Then
'            element.TextString = "Leo Liao"
'        End If
'        If element.TextString = "Person A" Then
'            element.TextString = "Person B"
'        End If
'        If element.TextString = "F" Then
'            element.TextString = "G"
'        End If
'------------------------------------------------------------------------
    Case "AcDbBlockReference"
        If element.name = "T210-a1-att" Then
        
            attribs = element.GetAttributes
            Set attref = attribs(8)  'REV is the 8th attribute
            attref.TextString = "09"
            
        End If
'------------------------------------------------------------------------
'----------------CECI block (block.ceciDetail)-----------------------------------------------
        
        If element.name = AL_Name("block.ceciDetail") Then
              For Each ent In ThisDrawing.Blocks(AL_Name("block.ceciDetail"))
                    Select Case (ent.EntityName)
                    Case "AcDbText"
                    
                        If ent.TextString = "Leo Liao" Then
                            ent.TextString = "Dereck Shih"
                        End If
                        
                    Case Else
                    End Select
              Next
        End If
'----------------CECI block (block.ceciDetail)-----------------------------------------------

    Case Else
    End Select
    Next

  End Sub
  
  Sub Example_SetXRecordData()
    ' This example creates a new XRecord if one doesn't exist,
    ' appends data to the XRecord, and reads it back.  To see data being added,
    ' run the example more than once.
    
    Dim TrackingDictionary As AcadDictionary, TrackingXRecord As AcadXRecord
    Dim XRecordDataType As Variant, XRecordData As Variant
    Dim ArraySize As Long, iCount As Long
    Dim DataType As Integer, Data As String, msg As String
    
    ' Unique identifiers to distinguish our XRecordData from other XRecordData
    Const TYPE_STRING = 1
    Const TAG_DICTIONARY_NAME = "ObjectTrackerDictionary"
    Const TAG_XRECORD_NAME = "ObjectTrackerXRecord"

    ' Connect to the dictionary in which the XRecord is stored
    On Error GoTo CREATE
    Set TrackingDictionary = ThisDrawing.Dictionaries(TAG_DICTIONARY_NAME)
    Set TrackingXRecord = TrackingDictionary.GetObject(TAG_XRECORD_NAME)
    On Error GoTo 0
    
    ' Get current XRecordData
    TrackingXRecord.GetXRecordData XRecordDataType, XRecordData
    
    ' If there is no array already, create one
    If VarType(XRecordDataType) And vbArray = vbArray Then
        ArraySize = UBound(XRecordDataType) + 1       ' Get the size of the data elements returned
        ArraySize = ArraySize + 1                        ' Increase to hold new data
    
        ReDim Preserve XRecordDataType(0 To ArraySize)
        ReDim Preserve XRecordData(0 To ArraySize)
    Else
        ArraySize = 0
        ReDim XRecordDataType(0 To ArraySize) As Integer
        ReDim XRecordData(0 To ArraySize) As Variant
    End If
    
    ' Append new XRecord Data
    '
    ' For this sample, we only append the current time to the XRecord
    XRecordDataType(ArraySize) = TYPE_STRING: XRecordData(ArraySize) = CStr(Now)
    TrackingXRecord.SetXRecordData XRecordDataType, XRecordData
    
    ' Read back all XRecordData entries
    TrackingXRecord.GetXRecordData XRecordDataType, XRecordData
    ArraySize = UBound(XRecordDataType)
    
    ' Retrieve and display stored XRecordData
    For iCount = 0 To ArraySize
        ' Get information for this element
        DataType = XRecordDataType(iCount)
        Data = XRecordData(iCount)
        
        If DataType = TYPE_STRING Then
            msg = msg & Data & vbCrLf
        End If
    Next
    
    MsgBox "The data in the XRecord is: " & vbCrLf & vbCrLf & msg, vbInformation
    
    Exit Sub

CREATE:
    ' Create the objects that hold the XRecordData
    If TrackingDictionary Is Nothing Then  ' Make sure the tracking object is there
        Set TrackingDictionary = ThisDrawing.Dictionaries.Add(TAG_DICTIONARY_NAME)
        Set TrackingXRecord = TrackingDictionary.AddXRecord(TAG_XRECORD_NAME)
    End If
    
    Resume
End Sub

Sub CoWork_Start()
Dim PauseTime As Double, Start As Double
Do
    PauseTime = 1    ' Set the pause time.
    Start = Timer    ' Set the time the pause starts.
    Do While Timer < Start + PauseTime
        DoEvents    ' Yield control to other programs.
        If Start + PauseTime > 86400 Then
            Start = Timer
        End If
    Loop
    
    ThisDrawing.Utility.Prompt Start
    
Loop
End Sub

Sub loadnet()

    ThisDrawing.SendCommand ("-netload" + vbCr + "" + vbCr)
End Sub

Sub GetTextToExcel()
Set xls = GetObject(, "Excel.Application")
   ' Create the selection set
    Dim returnObj As AcadObject
    Dim basePnt As Variant
    
    On Error GoTo Finish
    Dim Data() As String
    Set returnObj = Nothing
    ThisDrawing.Utility.GetEntity returnObj, basePnt, "Select an object"
Do While (returnObj.EntityName = "AcDbText")
    Data = Split(returnObj.TextString)
    a = 0
    For Each txt In Data
    If Trim(txt) <> "" Then
        xls.ActiveCell.Offset(0, a).Value = txt
        a = a + 1
    End If
    Next
    xls.ActiveCell.Offset(1, 0).Activate
    Set returnObj = Nothing
    ThisDrawing.Utility.GetEntity returnObj, basePnt, "Select an object"
Loop
Finish:

End Sub
