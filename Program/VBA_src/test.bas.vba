Sub Example_MSpace()
    ' This example creates a new paper space viewport.
    ' It then toggles the ability to edit in model space using
    ' the MSpace property.
    
    Dim pviewportObj As AcadPViewport
    Dim center(0 To 2) As Double
    Dim width As Double
    Dim height As Double
    
    ' Define the paper space viewport
    center(0) = 3: center(1) = 3: center(2) = 0
    width = 40
    height = 40
    
    ' Change from model space to paperspace
    ThisDrawing.ActiveSpace = acPaperSpace

    ' Create the paper space viewport
    Set pviewportObj = ThisDrawing.PaperSpace.AddPViewport(center, width, height)
    pviewportObj.Display True
    ThisDrawing.MSpace = True
    ThisDrawing.ActivePViewport = pviewportObj
    
    
    ' Find the current MSpace value
    'MsgBox "The ability to edit model space from this PViewport is " & IIf(ThisDrawing.MSpace, "on.", "off."), , "MSpace Example"
    
    ' Toggle the setting of MSpace
    ThisDrawing.MSpace = False
   ' MsgBox "The ability to edit model space from this PViewport is now " & IIf(ThisDrawing.MSpace, "on.", "off."), , "MSpace Example"

End Sub

Sub Example_SetView()
    ' This example creates a new view.
    ' It then changes the active viewport to
    ' the newly created view.
    
    ' First, open a sample drawing.
    'ThisDrawing.Application.Documents.Open "C:\AutoCAD\Sample\campus.dwg"
    
    ' Create a new view
    

    Dim viewObj As AcadView
    For Each element In ThisDrawing.Views
    
    Set viewObj = element
    Next
    
    ' Set the view characteristics
'    viewObj.Center(0) = 0.5: viewObj.Center(1) = 2.5
'    viewObj.width = 1
'    viewObj.height = 5
    
    ' Get the current active viewport
    
    Dim viewportObj As AcadViewport
    
    Set viewportObj = ThisDrawing.ActiveViewport
    
    'MsgBox "Change to the saved view.", , "SetView Example"
       
    ' Set the view in the viewport
    viewportObj.SetView viewObj
    

    ThisDrawing.ActiveViewport = viewportObj
    Dim zcenter(0 To 2) As Double
    ThisDrawing.Regen True
'    zcenter(0) = viewObj.width / 2
'    zcenter(1) = viewObj.height / 2
'    zcenter(2) = 0
'    AcadApplication.ZoomCenter zcenter, 5
End Sub

Sub Example_ActivePViewport()
   
    Dim newPViewport As AcadPViewport
    Dim viewXX As AcadView
    Dim CenterPoint(0 To 2) As Double
    Dim height As Double
    Dim width As Double
    height = 5#
    width = 5#
    CenterPoint(0) = 5#: CenterPoint(1) = 5#: CenterPoint(2) = 0#
    Dim view As AcadPViewport

    ' Create a paper space Viewport object
    ThisDrawing.ActiveSpace = acPaperSpace
    Set newPViewport = ThisDrawing.PaperSpace.AddPViewport(CenterPoint, width, height)
    ZoomAll
    newPViewport.Display (True)
    
    ' Before making a paper space Viewport active,
    ' the mspace property needs to be True

    ThisDrawing.MSpace = True
    
    
    
    
        Dim viewportObj As AcadViewport
    
        'Set viewportObj = ThisDrawing.ActiveViewport
        
        
        For Each element In ThisDrawing.Views
        
        Set viewXX = element
        
        Next
    'ThisDrawing.ActiveViewport.Target.Application (viewXX.name)
        
        'viewportObj.SetView viewXX
    newPViewport.ModelView
    ThisDrawing.ActivePViewport = newPViewport
    Dim zcenter(0 To 2) As Double
    ThisDrawing.Regen True
    ThisDrawing.MSpace = False
End Sub

Sub addviews()
Dim view As AcadPViewport
For Each element In ThisDrawing.Views

    Select Case (element.center)
'    Case "AcDbcircle"
'Set view = ThisDrawing.Views.Add("H001")
'    ' Set the view characteristics
'    view.Center(0) = 374: view.Center(1) = 313
'    view.Width = 450
'    view.height = 354
'    Case Else
    End Select
    Next
End Sub


Sub chtext2() 'Insert a string into the tag attribute
Dim SearchString, SearchChar, MyPos, MySpace, Myspace01
Dim MyString, FirstWord, LastWord, MidWords
Dim Tempa, Tempb, Tempc, cloud
Dim a
a = 4

    
    For Each element In ThisDrawing.ModelSpace

    Select Case (element.EntityName)
    Case "AcDbAttributeDefinition"
    
            MyString = element.TagString                        ' Create a string.
            'SearchChar = " "

            MyPos = Mid(MyString, 2, 1)

              If MyPos = 4 Then                ' The string to search for is ",".
                
                         FirstWord = Mid(MyString, 1, 2)           ' Return the text before it.
                        
                         LastWord = Mid(MyString, 3)         ' Return the text after it.
                         
                         element.TagString = FirstWord & "0" & LastWord  '================================Change this line (insert string)
                 
               End If
        
        If element.TextString = "" Then    '(This line is for crossovers, block name MAINPT1)
        
        element.TextString = element.TagString

        End If


    Case Else
    End Select
    Next

End Sub



Sub chtext1() 'Insert a string into the block attribute (for crossovers)
Dim SearchString, SearchChar, MyPos, MySpace, Myspace01
Dim MyString, FirstWord, LastWord, MidWords
Dim Tempa, Tempb, Tempc, cloud
Dim a
a = 4

    For Each element In ThisDrawing.ModelSpace

    Select Case (element.EntityName)
    Case "AcDbBlockReference"
    
    
        
        If element.name = "MAINPT1" Then    '(This line is for crossovers, block name MAINPT1)
        
        
        attribs = element.GetAttributes
        
        Set attref = attribs(6)
        
        If attref.TextString = " 25" Then         '======================================================Change this line (alignment code)
        
        Set attref = attribs(3)                  ' The string being searched (this line is for crossovers)
              
        MyString = attref.TextString                        ' Create a string.
        SearchChar = " "

        MyPos = InStr(1, MyString, SearchChar, 1)

        
              If MyPos > 0 Then                ' The string to search for is ",".

 
                
                         FirstWord = Mid(MyString, 1, MyPos)           ' Return the text before it.
                        
                         LastWord = Mid(MyString, MyPos)          ' Return the text after it.
                         
                         
                         attref.TextString = FirstWord & "JDCT2" & LastWord  '================================Change this line (insert string)
                 
               End If
        
        End If
        
        End If


    Case Else
    End Select
    Next

End Sub
Sub chtext()
Dim SearchString, SearchChar, MyPos, MySpace, Myspace01
Dim MyString, FirstWord, LastWord, MidWords
Dim Tempa, Tempb, Tempc, cloud
Dim a
a = 4

    For Each element In ThisDrawing.ModelSpace

    Select Case (element.EntityName)
    Case "AcDbBlockReference"
    
    
        If element.name = "ControlPoint" Then    '(This line is for the mainline)
        
        attribs = element.GetAttributes
        Set attref = attribs(8)                  ' The string being searched (this line is for the mainline)
          
        MyString = attref.TextString                        ' Create a string.
        SearchChar = "(EAST)"
        MySpace = " "
        MyPos = InStr(1, MyString, SearchChar, 1)
        Myspace01 = InStr(1, MyString, MySpace)
        
              If MyPos > 0 Then                ' The string to search for is ",".
                      If Myspace01 = 3 Then
                      a = 4
                      Else
                      a = 5
                      End If
                      
                 Mid(MyString, a, 2) = "RE"
                       
        
                
                         FirstWord = Mid(MyString, 1, MyPos - 1)          ' Return the text before it.
                 
                         attref.TextString = FirstWord
                 
               End If
        
        End If





    Case Else
    End Select
    Next

End Sub

Sub getVIEWID()
Open AL_ANSIPath(AL_Dir("Output") & "VIEWID.txt") For Output As #1
    For Each element In ThisDrawing.ModelSpace
        Select Case (element.EntityName)
            Case "AcDbBlockReference"
                    If element.name = "Profile" Then
                        pt = element.InsertionPoint
                        Print #1, str(pt(0)) + " " + str(pt(1))
                    End If
            Case Else
        End Select
    Next
Close #1
End Sub
Sub getGreenLineViewIntPointVa()
Open AL_ANSIPath(AL_Dir("Output") & "GreenLineViewIntPointVa.txt") For Output As #1
    For Each element In ThisDrawing.ModelSpace
        Select Case (element.EntityName)
            'Case "AcDbBlockReference"
            Case "AcDbCircle"
                    'If element.name = "Profile" Then
                    If element.Radius = "10" Then
                        'pt = element.InsertionPoint
                        pt = element.center
                        Print #1, str(pt(0)) & "," & str(pt(1)) '+ str(element.Rotation)
                    End If
            Case Else
        End Select
    Next
Close #1
End Sub
Sub getGreenLineViewIntPointHa()
Open AL_ANSIPath(AL_Dir("Output") & "GreenLineViewIntPointHa.txt") For Output As #1
    For Each element In ThisDrawing.ModelSpace
        Select Case (element.EntityName)
            Case "AcDbBlockReference"
                    If element.name = "HF" Then
                        pt = element.InsertionPoint
                        Print #1, str(pt(0)) + str(pt(1)) + str(element.Rotation)
                    End If
            Case Else
        End Select
    Next
Close #1
End Sub
Sub getpierpo()
'Open "E:\Pier.txt" For Output As #1
'    For Each element In ThisDrawing.ModelSpace
'        Select Case (element.EntityName)
'            Case "AcDbCircle"
'                    If element.color = acGreen Then
'                        pt = element.Center
'                        Print #1, str(pt(0)) + str(pt(1))
'                    End If
'            Case Else
'        End Select
'    Next
'Close #1
'Open "E:\Pier1.txt" For Output As #1
'    For Each element In ThisDrawing.ModelSpace
'        Select Case (element.EntityName)
'            Case "AcDbText"
'                    If Mid(Trim(element.TextString), 1, 3) = "RPN" Then
'                        pt = element.InsertionPoint
'                        Text = element.TextString
'                        Print #1, str(pt(0)) + str(pt(1)) + " " + Text
'                    End If
'            Case Else
'        End Select
'    Next
'Close #1
'Open "E:\Pier4.txt" For Output As #1
    For Each element In ThisDrawing.ModelSpace
        Select Case (element.EntityName)
            Case "AcDbMText"
                    If element.Layer = "01W" Then
                        pt = element.InsertionPoint
                        Text = element.TextString
                        Print #1, str(pt(0)) + str(pt(1)) + " " + Text
                    End If
            Case Else
        End Select
    Next
Close #1




End Sub
Sub getStationData() 'Get the station chainage
Open AL_ANSIPath(AL_Dir("Output") & "StationData.txt") For Output As #1
    For Each element In ThisDrawing.ModelSpace
        Select Case (element.EntityName)
            Case "AcDbMText"
                    If element.Layer = "842_T_ENZ" Then
                        pt = element.InsertionPoint
                        Text = element.TextString
                        Print #1, str(pt(0)) & "," & str(pt(1)) & "," & Text
                    End If
            Case Else
        End Select
    Next
Close #1
End Sub


Sub GetVpProperty()
    Dim vp As AcadPViewport
    Dim dummyView As AcadView
    Dim pt As Variant
    outputstr = ""
    a = 0
    For Each elem In ThisDrawing.PaperSpace
        Select Case (elem.EntityName)
        Case "AcDbViewport"
        a = a + 1
        If a = 2 Then
        elem.Display True
        pt = elem.Target
        outputstr = outputstr + str(pt(0)) & "," & str(pt(1)) & "," & str(1) + Chr(9)
'        outputstr = outputstr + pt
       Exit For
       End If
       Case Else
        End Select
    Next
        MsgBox outputstr
End Sub

Sub test()
'Change color 6 in the HSR title block to red
    For Each element In ThisDrawing.Blocks
    Select Case (element.name)
    Case "DWGFRAME"
            For Each anObj In element
                If anObj.color = 6 Then
                    anObj.color = acRed
                End If
            Next
    Case Else
    End Select
    Next

End Sub

Sub test2()
'Delete blocks with invalid names
    For Each element In ThisDrawing.Blocks
    If element.name = "" Then
        ThisDrawing.Blocks(element.name).Delete
        MsgBox "good"
    End If
    
    Next
End Sub

Sub test3()
'layername translation
a = 0
    Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\layername.txt") For Output As #1
    For Each element In ThisDrawing.Layers
'    If element.Name <> "0" Then
'        element.Name = "B" + Trim(str(a))
'        a = a + 1
'    End If
        Print #1, element.name
    Next
    Close #1
End Sub

Sub test4()
' change layer 60 to 61, set layer 61 off
ThisDrawing.Layers("60").name = "61"
ThisDrawing.Layers.Add "60"
ThisDrawing.Layers("61").LayerOn = False
End Sub

Sub test5()
' change LineTypeScale of line in block B in layer 30
            For Each centerline In ThisDrawing.Blocks("H")
                If centerline.Layer = "30" Then
                    centerline.LinetypeScale = 0.000375
                End If
            Next
            For Each centerline In ThisDrawing.PaperSpace
                If centerline.Layer = "45" Then
                    centerline.LinetypeScale = 0.000375
                End If
            Next
End Sub

Sub test6()
ThisDrawing.SendCommand ("-style" + vbCr + "STANDARD" + vbCr + "romans.shx" + vbCr + "" + vbCr + "" + vbCr + "" + vbCr + "" + vbCr + "" + vbCr + "" + vbCr + "wipeout" + vbCr + "f" + vbCr + "off" + vbCr + "regenall" + vbCr)
End Sub

Sub test7()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
            attribs = element.GetAttributes
            Set attref = attribs(15)
           DwgFileName = attref.TextString
        End If
    Case Else
    End Select
Next
        newName = ThisDrawing.Path + "\" + UCase(DwgFileName)
        oldname = ThisDrawing.Path + "\" + UCase(ThisDrawing.name)
    If UCase(ThisDrawing.name) <> UCase(DwgFileName) Then
        ThisDrawing.SaveAs newName
        ThisDrawing.Close False
        Kill AL_ANSIPath(oldname)
        ThisDrawing.Application.Documents.Open newName
    End If
End Sub

Sub DwgRevDescription()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then


            attribs = element.GetAttributes

            Set attref = attribs(7)
           attref.TextString = "15 DEC. 2004"
            Set attref = attribs(9)
           attref.StyleName = "dayump"
           attref.TextString = AL_Name("test.author")
            Set attref = attribs(13)
           attref.TextString = "A3"
            Set attref = attribs(14)
           attref.TextString = Left(attref.TextString, 21) + "/A3"
            Set attref = attribs(15)
           attref.TextString = Left(attref.TextString, 17) + "A3.DWG"
            Set attref = attribs(17)
           attref.TextString = "15 DEC. 2004 09:30"

            'Find an empty cell
            For b = 1 To 20
                BFOUND = True
                For c = 1 To 5
                        a = 13 + 5 * b + c
                        Set attref = attribs(a)
                       BFOUND = BFOUND And (Len(attref.TextString) = 0)
                Next
                If BFOUND Then Exit For
            Next

            'Find "A3"
'            For b = 1 To 20
'                BFOUND = True
'                        a = 13 + 5 * b + 0
'                        Set attref = attribs(a)
'                       BFOUND = ((attref.TextString) = "A3")
'                If BFOUND Then Exit For
'            Next

            a = 13 + 5 * (b + 0)
            Set attref = attribs(a)
           attref.TextString = "A3"
            Set attref = attribs(a + 1)
'           attref.TextString = "REVISED ACCORDING TO ALIGN."
          attref.TextString = "CORRECT DATA."
            Set attref = attribs(a + 2)
           attref.TextString = "K.M."
            Set attref = attribs(a + 3)
           attref.TextString = "DEC2004"
            Set attref = attribs(a + 4)
           attref.TextString = "P.J."
           
'            a = 13 + 5 * (b + 1)
'            Set attref = attribs(a + 1)
'           attref.TextString = "ON CIVIL AS-BUILT."
'
'            a = 13 + 5 * (b + 2)
'            Set attref = attribs(a + 1)
'           attref.TextString = "LTR. 04CZSS01601 DTD. 9AUG04."
'
'           'add {
'            'X = 0.1694     Y = 0.0313
'           pt = element.InsertionPoint
'
'           ' add cloud
'           Set anObj = ThisDrawing.PaperSpace.InsertBlock(pt, "D:\High Speed\Blocks\A4 cloud.dwg", 1, 1, 1, 0)
'           anObj.Layer = "60"
'
'           pt(0) = pt(0) + 0.1694 + (Int(b / 5) - 1) * 0.1204 + 0.001
'           pt(1) = pt(1) + 0.0313 + 0.0095 * (3 - (b Mod 5)) + 0.0066
'
'           Set anObj = ThisDrawing.PaperSpace.AddText("{", pt, 0.006 * 2)
'           With anObj
'                .Color = acRed
'                .Layer = "1"
'                .StyleName = "ROMANS"
'                .ScaleFactor = 0.75
'            End With
           
        End If

'        If element.Name = "DSL_ADVANCE_A2" Then
'
'
'            attribs = element.GetAttributes
'
'            Set attref = attribs(1)
'           attref.TextString = "8"
'        End If

    Case Else
    End Select
Next

End Sub

Sub test8()
'check layer "61" exist
BFOUND = 0
For Each clayer In ThisDrawing.Layers
    If clayer.name = "62" Then
        BFOUND = 1
        Exit For
    End If
Next
' if not found create layer "61"
If BFOUND Then
    ThisDrawing.Layers("62").name = "61"
    Else
    ThisDrawing.Layers.Add "61"
    ThisDrawing.Layers("61").LayerOn = False
End If
For Each element In ThisDrawing.PaperSpace
    Select Case (element.Layer)
    Case "60"
        element.Layer = "61"
    Case Else
    End Select
Next
End Sub

Sub test9()
'set current layer and color
    ThisDrawing.ActiveLayer = ThisDrawing.Layers("60")
    ThisDrawing.SetVariable "CECOLOR", Trim(str(acYellow))
End Sub

Sub test10()
    Dim templateFileName As String
    templateFileName = AL_Dir("Templates") & "acadiso.dwt"
    
    AutoCAD.Documents.Add AL_Dir("Templates") & "acadiso.dwt"

End Sub


Sub testofview()
''Add a viewport, turn it on, and make it a floating viewport
'Dim cpoint(0 To 2) As Double
'cpoint(0) = 130
'cpoint(1) = 100
'cpoint(2) = 0
'Set anObj = ThisDrawing.PaperSpace.AddPViewport(cpoint, 200, 100)
'anObj.ViewportOn = True
'    anObj.Display True
'
'ThisDrawing.MSpace = True
'ThisDrawing.ActivePViewport = anObj
MsgBox stringdivide("REVISED TURNOUT CHAINAGE TO COMMON CENTERLINE TK CHAINAGE.", 35, 1)

MsgBox stringdivide("REVISED TURNOUT CHAINAGE TO COMMON CENTERLINE TK CHAINAGE.", 35, 4)
End Sub

Function stringdivide(sourcestring, nLength, n) As String
    d = sourcestring
    For b = 1 To n
        a = 1
        Do
            a = InStr(a + 1, d, " ")
        Loop Until a >= nLength Or Len(d) < nLength
    Next
End Function

Sub loadarx()
Open AL_ANSIPath(AL_Dir("Output") & "arxload.txt") For Input As #1
'Do
    Line Input #1, temp
    AutoCAD.loadarx Trim(temp)
'    Line Input #1, temp
'    AutoCAD.loadarx Trim(temp)
'    Line Input #1, temp
'    AutoCAD.loadarx Trim(temp)
'    Line Input #1, temp
'    AutoCAD.loadarx Trim(temp)
'Loop Until EOF(1)
Close #1
'ThisDrawing.SendCommand "MYCOMMANDLOCAL" + vbCr
'ThisDrawing.SendCommand "jig" + vbCr
End Sub

Sub unloadarx()
Open AL_ANSIPath(AL_Dir("Output") & "arxload.txt") For Input As #1
'Do
    Line Input #1, temp1
'    Line Input #1, temp2
'    Line Input #1, temp3
'    AutoCAD.unloadarx Trim(temp3)
'    AutoCAD.unloadarx Trim(temp2)
    AutoCAD.unloadarx Trim(temp1)
'    Line Input #1, temp2
'    AutoCAD.unloadarx Trim(temp2)
'Loop Until EOF(1)
Close #1
'ThisDrawing.SendCommand ("chmarklocal" + vbCr)
End Sub

Sub Selectarx()
    Dim sFilter As String
    'set the filter: show text files and all the files
    sFilter = "AutoCAD Drawing (*.arx)|*.arx"
    'let the user select a file, ensuring that it exists
    RetVal = ShowOpenFileDialog(AL_T("txt.selectTheFileToOpen"), sFilter, "dwg", _
  "", OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST Or OFN_EXPLORER)
Open AL_ANSIPath(AL_Dir("Output") & "arxload.txt") For Output As #1
    Print #1, RetVal
Close #1
End Sub

Sub ADDBRACKET()
Dim pt(0 To 2) As Double
        pt(0) = 0.1694 + (Int(0 / 5) - 1) * 0.1204
        pt(1) = 0.0313 + 0.0095 * (3 - (b Mod 5))
          Set anObj = ThisDrawing.PaperSpace.AddText("{", pt, 0.006 * 3)
           With anObj
                .color = acRed
                .Layer = "1"
                .StyleName = "ROMANS"
                .ScaleFactor = 0.75
            End With

End Sub

Sub test11()
    blockName = "V" + Mid(ThisDrawing.name, 15, 3)

    ThisDrawing.SendCommand ("blockout" + vbCr + blockName + vbCr + blockName + vbCr)

End Sub

' Make a more smooth curve
Sub makespline()
Dim pt(0 To 1, 0 To 3) As Double
Dim Object As Object
Dim pointsArray As Variant
Dim PickedPoint As Variant, TransMatrix As Variant, ContextData As Variant
Do
On Error GoTo finishsub
ThisDrawing.Utility.GetSubEntity Object, PickedPoint, TransMatrix, ContextData

pointsArray = Object.Coordinates
Pt_No = (UBound(pointsArray) - LBound(pointsArray) + 1) / 2
        Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\curvefit.txt") For Output As #1
        Print #1, pointsArray(1)
For b = 1 To Pt_No - 3
        For a = 0 To 3
            pt(0, a) = pointsArray(2 * (b + a) - 2)
            pt(1, a) = pointsArray(2 * (b + a) - 1)
        Next
    
        t = 0.5
        Interval = 0.5
        Do
            x = (1 - t) ^ 3 * pt(0, 0) + 3 * (1 - t) ^ 2 * t * pt(0, 1) + 3 * (1 - t) * t ^ 2 * pt(0, 2) + t ^ 3 * pt(0, 3)
            If x > pt(0, 1) Then
                t = t - Interval
            Else
                t = t + Interval
            End If
            Interval = Interval / 2
        Loop Until Abs(x - pt(0, 1)) < 0.00001
        
    Print #1, (1 - t) ^ 3 * pt(1, 0) + 3 * (1 - t) ^ 2 * t * pt(1, 1) + 3 * (1 - t) * t ^ 2 * pt(1, 2) + t ^ 3 * pt(1, 3)
        
    
    Next
        t = 0.5
        Interval = 0.5
        Do
            x = (1 - t) ^ 3 * pt(0, 0) + 3 * (1 - t) ^ 2 * t * pt(0, 1) + 3 * (1 - t) * t ^ 2 * pt(0, 2) + t ^ 3 * pt(0, 3)
            If x > pt(0, 2) Then
                t = t - Interval
            Else
                t = t + Interval
            End If
            Interval = Interval / 2
        Loop Until Abs(x - pt(0, 2)) < 0.00001
        
    Print #1, (1 - t) ^ 3 * pt(1, 0) + 3 * (1 - t) ^ 2 * t * pt(1, 1) + 3 * (1 - t) * t ^ 2 * pt(1, 2) + t ^ 3 * pt(1, 3)
    
    Print #1, pointsArray(2 * Pt_No - 1)
    Close #1
    Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\curvefit.txt") For Input As #1
        rindex = 0
        Do
            Line Input #1, temp
            pointsArray(2 * rindex + 1) = temp
            rindex = rindex + 1
        Loop Until EOF(1)
    Close #1
    Object.Erase
ThisDrawing.ModelSpace.AddLightWeightPolyline (pointsArray)
Loop

finishsub:
End Sub

'GetEGL
Sub GetEGL()
Dim pt(0 To 1, 0 To 3) As Double
Dim Object As Object
Dim pointsArray As Variant
Dim PickedPoint As Variant, TransMatrix As Variant, ContextData As Variant
On Error GoTo finishsub
ThisDrawing.Utility.GetSubEntity Object, PickedPoint, TransMatrix, ContextData

pointsArray = Object.Coordinates
Pt_No = (UBound(pointsArray) - LBound(pointsArray) + 1) / 2
    Open AL_ANSIPath(AL_Dir("Output") & "Right.txt") For Output As #1
    For b = 0 To Pt_No - 1
        Print #1, pointsArray(2 * b); Chr(9); pointsArray(2 * b + 1)
    Next
    Close #1

finishsub:
End Sub

Sub GetPointTest()
    Dim returnPnt As Variant
    On Error Resume Next
    returnPnt = ThisDrawing.Utility.GetPoint(, "Pick a point: ")
    
    If Err Then
        Err.Clear
        MsgBox "End"
    Else
        ' Display point coordinates
        MsgBox "The WCS of the point is: " & returnPnt(0) & ", " & returnPnt(1) & ", " & returnPnt(2), , "GetInput Example"
    End If

End Sub

Sub insertBack()
Dim pt1(0 To 2) As Double
            pt1(0) = 0
            pt1(1) = 0
            pt1(2) = 0
            
                Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, AL_Dir("Output") & "back.dwg", 1, 1, 1, 0)
                anObj.Layer = "63"

End Sub

'Function for calculation of Left or Right hand turn
Function LeftRight(X1, Y1, X2, Y2, X3, Y3) As Integer
    UX = X2 - X1
    UY = Y2 - Y1
    VX = X3 - X2
    VY = Y3 - Y2
    LeftRight = -Sgn(UX * VY - UY * VX)
End Function

Sub Pick3P()
Do
    Dim returnPnt1 As Variant
    Dim returnPnt2 As Variant
    Dim returnPnt3 As Variant
    On Error GoTo exitsub
    returnPnt1 = ThisDrawing.Utility.GetPoint(, "Pick 1st point: " + vbCr)
    returnPnt2 = ThisDrawing.Utility.GetPoint(, vbCr + "Pick 2nd point: " + vbCr)
    returnPnt3 = ThisDrawing.Utility.GetPoint(, vbCr + "Pick 3rd point: ")
    
    ThisDrawing.Utility.Prompt LeftRight(returnPnt1(0), returnPnt1(1), returnPnt2(0), returnPnt2(1), returnPnt3(0), returnPnt3(1))
    ThisDrawing.Utility.Prompt " "
Loop
exitsub:
End Sub

Sub listallfontfile()
Open AL_ANSIPath(AL_Dir("Output") & "font.txt") For Output As #1
For Each FontStyle In ThisDrawing.TextStyles
    Print #1, FontStyle.name + Chr(9) + FontStyle.fontFile + Chr(9) + FontStyle.BigFontFile
Next
Close #1
End Sub

Sub fillet()
On Error GoTo continue
    ThisDrawing.SelectionSets("Curves").Delete
continue:
    Set sset = ThisDrawing.SelectionSets.Add("Curves")
    ThisDrawing.Utility.Prompt (Chr(13) & AL_T("prm.selectTheFirstLineThen"))
    sset.SelectOnScreen
    pt1 = sset.Item(0).EndPoint
    pt2 = sset.Item(1).EndPoint
    pt1str = Format(pt1(0), "0.0000000") + "," + Format(pt1(1), "0.0000000")
    pt2str = Format(pt2(0), "0.0000000") + "," + Format(pt2(1), "0.0000000")
    ThisDrawing.SendCommand ("fillet" & vbCr & "r" & vbCr & "0" & vbCr & pt1str & vbCr & pt2str & vbCr)
    sset.Delete
End Sub

Sub test12()
'Change color 6 in the HSR title block to red
    For Each element In ThisDrawing.Blocks
    Select Case (element.name)
    Case "MAINLINEPT1"
            For Each anObj In element
'                If anObj.Color = 6 Then
                    anObj.color = acRed
'                End If
            Next
    Case Else
    End Select
    Next

End Sub

Sub fillAttwithnumber()
    For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "title-att" Then
        
            attribs = element.GetAttributes
            For a = 0 To 200
            Set attref = attribs(a)
            attref.TextString = Format(a, "AT000")
            Next
            
        End If
    Case Else
    End Select
    Next

End Sub

Sub getMtext()
'Extract the mtext content to station.txt
Open AL_ANSIPath(AL_Dir("Output") & "station.txt") For Output As #1
    For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbMText"
       If InStr(1, element.TextString, "R0") Then
            Print #1, element.TextString + " "
       End If
       If InStr(1, element.TextString, "R1") Then
            Print #1, element.TextString + " "
       End If
       If InStr(1, element.TextString, "R2") Then
            Print #1, element.TextString + " "
       End If
    Case Else
    End Select
    Next
Close #1
End Sub

Sub getGLtext()
X1 = 512965.6
X2 = 524765
Y1 = 2716710.7
Y2 = 2716718
'Extract the mtext content to station.txt
Open AL_ANSIPath(AL_Dir("Output") & "station.txt") For Output As #1
    For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbMText", "AcDbText"
        pt = element.InsertionPoint
        If (pt(0) - X1) * (pt(0) - X2) < 0 And (pt(1) - Y1) * (pt(1) - Y2) < 0 Then
        Print #1, str(pt(0)) + Chr(9) + element.TextString
        End If
    Case Else
    End Select
    Next
Close #1
End Sub

Sub getGLelevation()
Open AL_ANSIPath(AL_Dir("Output") & "GL.txt") For Output As #1
    For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbLine", "AcDbText"
        If element.color = 123 Then
        pt = element.EndPoint
            If pt(1) = -200 Then
                Print #1, str(pt(0)) + Chr(9)
            Else
                Print #1, str(pt(0)) + Chr(9) + str(pt(1))
            End If
        End If
    Case Else
    End Select
    Next
Close #1
End Sub

Sub PutextraData()

End Sub

Sub DetachXref()
    For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        Dim name As String
        name = "North"
        If element.name = name Then
            ThisDrawing.Blocks.Item(name).Detach
        End If
    Case Else
    End Select
    Next

End Sub

Function BlockExist(name As String) As Boolean
BlockExist = False
For Each blkRef In ThisDrawing.Blocks
  If blkRef.name = name Then
    BlockExist = True
  End If
Next blkRef
End Function

Sub Example_ObjectIDToObject()
    ' This example creates a spline in model space, and returns the
    ' handle for the spline. Then the spline is returned from the handle and colored.
    
    ' Create the spline
    Dim splineObj As AcadSpline
    Dim startTan(0 To 2) As Double
    Dim endTan(0 To 2) As Double
    Dim fitPoints(0 To 8) As Double
    
    startTan(0) = 0.5: startTan(1) = 0.5: startTan(2) = 0
    endTan(0) = 0.5: endTan(1) = 0.5: endTan(2) = 0
    fitPoints(0) = 1: fitPoints(1) = 1: fitPoints(2) = 0
    fitPoints(3) = 5: fitPoints(4) = 5: fitPoints(5) = 0
    fitPoints(6) = 10: fitPoints(7) = 0: fitPoints(8) = 0
    Set splineObj = ThisDrawing.ModelSpace.AddSpline(fitPoints, startTan, endTan)
    
    ZoomAll
    
    Dim objID As LongPtr
    objID = splineObj.ObjectID
    MsgBox "The objectID of the Spline is: " & objID, , "ObjectIDToObject Example"
        
    ' Find an object from a given objectID
    Dim tempObj As AcadObject
    Set tempObj = ThisDrawing.ObjectIdToObject(objID)

    ' Now use the newly initialized object variable to color the object
    Dim color As AcadAcCmColor
    Set color = AcadApplication.GetInterfaceObject("AutoCAD.AcCmColor.20")
    color.SetRGB 80, 100, 244
    
    tempObj.TrueColor = color
    
    ThisDrawing.Regen True
    MsgBox "The Spline is now blue.", , "ObjectIDToObject Example"
    
End Sub

Sub getbug()
    For Each Item In ThisDrawing.Layers
        Select Case UCase(Item.Linetype)
        Case "CONTINUOUS", "DOT", "DASHED", "DASHEDX2", "DASHDOT", "HIDDEN", "DIVIDE", "CENTER", "BYLAYER", "BYBLOCK"
        Case Else
            Set Obj = Item
            Obj.Linetype = "CONTINUOUS"
        End Select
    Next
    For Each Item In ThisDrawing.ModelSpace
        Select Case UCase(Item.Linetype)
        Case "CONTINUOUS", "DOT", "DASHED", "DASHEDX2", "DASHDOT", "HIDDEN", "DIVIDE", "CENTER", "BYLAYER", "BYBLOCK"
        Case Else
            Set Obj = Item
            Obj.Linetype = "CONTINUOUS"
        End Select
    Next

    For Each Item In ThisDrawing.PaperSpace
        Select Case UCase(Item.Linetype)
        Case "CONTINUOUS", "DOT", "DASHED", "DASHEDX2", "DASHDOT", "HIDDEN", "DIVIDE", "CENTER", "BYLAYER", "BYBLOCK"
        Case Else
            Set Obj = Item
            Obj.Linetype = "CONTINUOUS"
        End Select
    Next

End Sub


Sub layoutTest()
    ThisDrawing.ActiveLayout = ThisDrawing.Layouts.Item(0)
    ThisDrawing.ActiveLayout = ThisDrawing.Layouts.Item(1)
    ThisDrawing.ActiveLayout = ThisDrawing.Layouts.Item(2)
End Sub

Sub layoutSetup()
    For a = 1 To 20
        ThisDrawing.Layouts.Add Format(a, "000")
        '("Layout" + Trim(str(a)))
    Next
'    For a = 20 To 1 Step -1
'        ThisDrawing.Layouts(a).Delete
'    Next

End Sub

Sub changeXrefNo()
Dim DwgNo As Integer
For Each XrefNo In ThisDrawing.PaperSpace
    If XrefNo.EntityName = "AcDbText" Then
        If Left(XrefNo.TextString, 22) = "F611/TK 0801/0503C-01/" Then
            DwgNo = Right(XrefNo.TextString, 3)
            XrefNo.TextString = "F611/TK 5020/0505A-01/" + Format(DwgNo - 48, "000")
        End If
    End If
Next
End Sub

Public Sub testRings()
    'Create a Rings object
    Dim o As rings
    Set o = ThisDrawing.ModelSpace.AddCustomObject("AsdkRings")
    'Set object's radius, normal, center and number of rings
    o.Radius = 5
    Dim n(0 To 2) As Double
    n(2) = 1
    o.normal = n
    Dim c(0 To 2) As Double
    o.center = c
    o.rings = 4
End Sub

Public Sub testSquare()
    'Create a Rings object
    Dim o As AcadObject
    Set o = ThisDrawing.ModelSpace.AddCustomObject("AsdkSquare")
    'Set object's radius, normal, center and number of rings
    o.Number = "Jack"
    o.SquareSize = 10
    Dim c(0 To 2) As Double
    o.CenterPoint = c
End Sub

Public Sub testRadialDim()
    Dim center(0 To 2) As Double
    Dim chord(0 To 2) As Double
    center(0) = 0
    center(1) = 0
    center(2) = 0
    chord(0) = 5
    chord(1) = 5
    chord(2) = 0
    Set Obj = ThisDrawing.ModelSpace.AddDimRadial(center, chord, 0)
End Sub

Sub Example_AddDimRadialLarge()
    Dim PI As Double: PI = 3.141592
    Dim oMS As AcadModelSpace
    Set oMS = ThisDrawing.ModelSpace
    
    Dim ptCenter(2) As Double
    Dim oA As AcadArc
    Set oA = oMS.AddArc(ptCenter, 10, PI / 3, PI * 3 / 4)

    Dim ptChordPoint(2) As Double
    ptChordPoint(0) = 0: ptChordPoint(1) = 10: ptChordPoint(2) = 0

    Dim ptOverrideCenter(2) As Double
    ptOverrideCenter(0) = -3: ptOverrideCenter(1) = -6: ptOverrideCenter(2) = 0
    
    Dim ptJogPoint(2) As Double
    ptJogPoint(0) = 0: ptJogPoint(1) = 5: ptJogPoint(2) = 0

    Dim oDimRadialLarge As AcadDimRadialLarge
    Set oDimRadialLarge = oMS.AddDimRadialLarge(oA.center, ptChordPoint, ptOverrideCenter, ptJogPoint, PI / 4)

    Dim ptTextPosition(2) As Double
    ptTextPosition(0) = 0: ptTextPosition(1) = 6: ptTextPosition(2) = 0
    oDimRadialLarge.TextPosition = ptTextPosition
    
    Update
    ZoomExtents
End Sub

Public Sub testAcDbClothoid()
    'Create a AcDbClothoid object
    Dim o As AcDbClothoidWrapper
    Dim Object As Object
    Dim pt1 As Variant
    Dim pt2 As Variant
    Dim PickedPoint As Variant

    Set o = ThisDrawing.ModelSpace.AddCustomObject("AcDbClothoid")
    
    ThisDrawing.Utility.GetEntity Object, PickedPoint, "Select an object"
    Select Case Object.EntityName
    Case "AcDbLine"
        pt1 = Object.StartPoint
        pt2 = Object.EndPoint
        If rtopr(pt1(0) - PickedPoint(0), pt1(1) - PickedPoint(1)) <= rtopr(pt2(0) - PickedPoint(0), pt2(1) - PickedPoint(1)) Then
            StartPt = pt1
            StartAzimuth = Object.Angle - WorksheetFunction.PI()
        Else
            StartPt = pt2
            StartAzimuth = Object.Angle
        End If
    Case Else
    End Select
    
    o.StartPoint = StartPt
    o.EndCurvature = 0.004
    o.length = 25
    o.StartAzimuth = StartAzimuth
    o.StartChainage = 100
    o.color = acCyan
    
End Sub

Sub ObjAttribTest()
Dim Object As AcadObject
Dim PickedPoint As Variant
    ThisDrawing.Utility.GetEntity Object, PickedPoint, "Select an object"
    a = 1
End Sub


Sub Ch10_ViewXData()
 ' Find the selection created in previous example
 Dim sset As Object
    Set sset = ThisDrawing.SelectionSets.Add("Markers1")
    sset.SelectOnScreen
 ' Define the xdata variables to hold xdata information
 Dim xdataType As Variant
 Dim xdata As Variant
 Dim xd As Variant
 
 'Define index counter
 Dim xdi As Integer
 xdi = 0
 
 ' Loop through the objects in the selection set
 ' and retrieve the xdata for the object
 Dim msgstr As String
 Dim appName As String
 Dim ent As AcadEntity
 appName = "TRACK"
 For Each ent In sset
 msgstr = ""
 xdi = 0
 
 ' Retrieve the appName xdata type and value
 ent.GetXData appName, xdataType, xdata
 
 ' If the xdataType variable is not initialized, there
 ' was no appName xdata to retrieve for that entity
 If VarType(xdataType) <> vbEmpty Then
 For Each xd In xdata
 msgstr = msgstr & vbCrLf & xdataType(xdi) _
 & ": " & xd
 xdi = xdi + 1
 Next xd
 End If
 
 ' If the msgstr variable is NULL, there was no xdata
 If msgstr = "" Then msgstr = vbCrLf & "NONE"
 MsgBox appName & " xdata on " & ent.ObjectName & _
 ":" & vbCrLf & msgstr
 Next ent
 
 sset.Delete
End Sub


Sub regTest()
MsgBox GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
End Sub

Sub Example_AddExtrudedSolidAlongPath()
    ' This example extrudes a solid from a region
    ' along a path defined by a spline.
    ' The region is created from an arc and a line.
    
    Dim curves(0 To 1) As AcadEntity

    ' Define the arc
    Dim CenterPoint(0 To 2) As Double
    Dim Radius As Double
    Dim startAngle As Double
    Dim endAngle As Double
    CenterPoint(0) = 5#: CenterPoint(1) = 3#: CenterPoint(2) = 0#
    Radius = 2#
    startAngle = 0
    endAngle = 3.141592
    Set curves(0) = ThisDrawing.ModelSpace.AddArc(CenterPoint, Radius, startAngle, endAngle)
    
    ' Define the line
    Set curves(1) = ThisDrawing.ModelSpace.AddLine(curves(0).StartPoint, curves(0).EndPoint)
        
    ' Create the region
    Dim regionObj As Variant
    regionObj = ThisDrawing.ModelSpace.AddRegion(curves)
    
    ' Define the extrusion path (spline object)
    Dim splineObj As AcadSpline
    Dim startTan(0 To 2) As Double
    Dim endTan(0 To 2) As Double
    Dim fitPoints(0 To 8) As Double
    
    ' Define the Spline Object
    startTan(0) = 10: startTan(1) = 10: startTan(2) = 10
    endTan(0) = 10: endTan(1) = 10: endTan(2) = 10
    fitPoints(0) = 0: fitPoints(1) = 10: fitPoints(2) = 10
    fitPoints(0) = 10: fitPoints(1) = 10: fitPoints(2) = 10
    fitPoints(0) = 15: fitPoints(1) = 10: fitPoints(2) = 10
    Set splineObj = ThisDrawing.ModelSpace.AddSpline(fitPoints, startTan, endTan)
    
    ' Create the solid
    Dim solidObj As Acad3DSolid
    Set solidObj = ThisDrawing.ModelSpace.AddExtrudedSolidAlongPath(regionObj(0), splineObj)
    ZoomAll
    
End Sub

Public Sub GetPolylineAlignment()
    Dim OldCoords As Variant
    Dim Entity As AcadEntity
    Dim i As Integer
    Dim j As Integer
    Dim PickPoint As Variant
    Dim Polyline As AcadPolyline
    Dim Polyline1 As AcadLWPolyline
    
    Set xls = GetObject(, "Excel.Application")

    ThisDrawing.Utility.GetEntity Entity, PickPoint, "Select a polyline..."
    
    If TypeOf Entity Is AcadPolyline Then
        Set Polyline = Entity
        OldCoords = Polyline.Coordinates
        ReDim NewCoords(LBound(OldCoords) To UBound(OldCoords)) As Double
        j = LBound(NewCoords)
        For i = UBound(OldCoords) To LBound(OldCoords) + 1 Step -3
            NewCoords(j) = OldCoords(i - 2)
            NewCoords(j + 1) = OldCoords(i - 1)
            j = j + 3
        Next i
        Polyline.Coordinates = NewCoords
    End If
    
    If TypeOf Entity Is AcadLWPolyline Then
        Set Polyline1 = Entity
        OldCoords = Polyline1.Coordinates
        j = 0
        k = 0
        For i = LBound(OldCoords) To UBound(OldCoords) - 2 Step 2
            pieceLength = rtopr(OldCoords(i + 2) - OldCoords(i), OldCoords(i + 3) - OldCoords(i + 1))
            If pieceLength < 9.17 Then
                SpiralLength = SpiralLength + pieceLength
            Else
                If SpiralLength > 0 Then
                    'write SpiralLength to Excel
                    xls.ActiveCell.Offset(k, 0).Value = Round(SpiralLength, 3)
                    xls.ActiveCell.Offset(k, 1).Value = "CUBICJPN"
                    k = k + 1
                    SpiralLength = 0
                End If
                If Abs(Polyline1.GetBulge(j)) > 0 Then
                    'Calculate Radius the write Radius and Length to Excel
                    a = Polyline1.GetBulge(j)
                    xls.ActiveCell.Offset(k, 1).Value = Round(-pieceLength * (a * a + 1) / (4 * a), 3)
                    xls.ActiveCell.Offset(k, 0).Value = Abs(xls.ActiveCell.Offset(k, 1).Value * 4 * WorksheetFunction.Atan2(1, a))
                    k = k + 1
                    a = 0
                Else
                    'Write straight Length to excel
                    xls.ActiveCell.Offset(k, 0).Value = pieceLength
                    xls.ActiveCell.Offset(k, 1).Value = "STRAIGHT"
                    k = k + 1
                    a = 0
                End If
            End If
            j = j + 1
        Next i
    End If
    
End Sub


Public Sub ReversePolyline()
    Dim NewCoords As Variant
    Dim OldCoords As Variant
    Dim Entity As AcadEntity
    Dim i As Integer
    Dim j As Integer
    Dim PickPoint As Variant
    Dim Polyline As AcadPolyline
    Dim Polyline1 As AcadLWPolyline
    
    ThisDrawing.Utility.GetEntity Entity, PickPoint, "Select a polyline..."
    
    If TypeOf Entity Is AcadPolyline Then
        Set Polyline = Entity
        OldCoords = Polyline.Coordinates
        ReDim NewCoords(LBound(OldCoords) To UBound(OldCoords)) As Double
        j = LBound(NewCoords)
        For i = UBound(OldCoords) To LBound(OldCoords) + 1 Step -3
            NewCoords(j) = OldCoords(i - 2)
            NewCoords(j + 1) = OldCoords(i - 1)
            j = j + 3
        Next i
        Polyline.Coordinates = NewCoords
    End If
    
    If TypeOf Entity Is AcadLWPolyline Then
        Set Polyline1 = Entity
        OldCoords = Polyline1.Coordinates
        a = Polyline1.GetBulge(0)
        ReDim NewCoords(LBound(OldCoords) To UBound(OldCoords)) As Double
        j = LBound(NewCoords)
        For i = UBound(OldCoords) To LBound(OldCoords) + 1 Step -2
            NewCoords(j) = OldCoords(i - 1)
            NewCoords(j + 1) = OldCoords(i)
            j = j + 2
        Next i
        Polyline.Coordinates = NewCoords
    End If
    
End Sub

Public Function MeJoinPline(FstPol As AcadLWPolyline, NxtPol As AcadLWPolyline, _
                            FuzVal As Double) As Boolean
    Dim FstArr() As Double
    Dim NxtArr() As Double
    Dim TmpPnt(0 To 1) As Double
    Dim FstLen As Long
    Dim NxtLen As Long
    Dim VtxCnt As Long
    Dim FstCnt As Long
    Dim NxtCnt As Long
    Dim RevFlg As Boolean
    Dim RetVal As Boolean
    With FstPol
        FstArr = .Coordinates
        NxtArr = NxtPol.Coordinates
        FstLen = UBound(FstArr)
        NxtLen = UBound(NxtArr) '<-Fst<-Nxt
        If MePointsEqual(FstArr, 1, NxtArr, NxtLen, FuzVal) Then
            MeReversePline FstPol
            FstArr = .Coordinates
            MeReversePline NxtPol
            NxtArr = NxtPol.Coordinates
            RevFlg = True
            RetVal = True '<-FstNxt->
        ElseIf MePointsEqual(FstArr, 1, NxtArr, 1, FuzVal) Then
            MeReversePline FstPol
            FstArr = .Coordinates
            RevFlg = True
            RetVal = True 'Fst-><-Nxt
        ElseIf MePointsEqual(FstArr, FstLen, NxtArr, NxtLen, FuzVal) Then
            MeReversePline NxtPol
            NxtArr = NxtPol.Coordinates
            RevFlg = False
            RetVal = True 'Fst->Nxt->
        ElseIf MePointsEqual(FstArr, FstLen, NxtArr, 1, FuzVal) Then
            RevFlg = False
            RetVal = True
        Else
            RetVal = False
        End If
        If RetVal Then
            FstCnt = (FstLen - 1) / 2
            NxtCnt = 0
            .SetBulge FstCnt, NxtPol.GetBulge(NxtCnt)
            For VtxCnt = 2 To NxtLen Step 2
                FstCnt = FstCnt + 1
                NxtCnt = NxtCnt + 1
                TmpPnt(0) = NxtArr(VtxCnt)
                TmpPnt(1) = NxtArr(VtxCnt + 1)
                .AddVertex FstCnt, TmpPnt
                .SetBulge FstCnt, NxtPol.GetBulge(NxtCnt)
            Next VtxCnt
            .Update
            NxtPol.Delete
            If RevFlg Then
                MeReversePline FstPol
            End If
        End With
        MeJoinPline = RetVal
    End Function
    ' -----
    Public Function MeReversePline(PolObj As AcadLWPolyline)
        Dim NewArr() As Double
        Dim BlgArr() As Double
        Dim OldArr() As Double
        Dim SegCnt As Long
        Dim ArrCnt As Long
        Dim ArrLen As Long
        With PolObj
            OldArr = .Coordinates
            ArrLen = UBound(OldArr)
            SegCnt = (ArrLen - 1) / 2
            ReDim NewArr(0 To ArrLen)
            ReDim BlgArr(0 To SegCnt + 1)
            For ArrCnt = SegCnt To 0 Step -1
                BlgArr(ArrCnt) = .GetBulge(SegCnt - ArrCnt) * -1
            Next ArrCnt
            For ArrCnt = ArrLen To 0 Step -2
                NewArr(ArrLen - ArrCnt + 1) = OldArr(ArrCnt)
                NewArr(ArrLen - ArrCnt) = OldArr(ArrCnt - 1)
            Next ArrCnt
            .Coordinates = NewArr
            For ArrCnt = 0 To SegCnt
                .SetBulge ArrCnt, BlgArr(ArrCnt + 1)
            Next ArrCnt
            .Update
        End With
    End Function
        ' -----
    Public Function MePointsEqual(FstArr, FstPos As Long, NxtArr, NxtPos As Long, _
                                    FuzVal As Double) As Boolean
        Dim XcoDst As Double
        Dim YcoDst As Double
        XcoDst = FstArr(FstPos - 1) - NxtArr(NxtPos - 1)
        YcoDst = FstArr(FstPos) - NxtArr(NxtPos)
        MePointsEqual = (Sqr(XcoDst ^ 2 + YcoDst ^ 2) < FuzVal)
    End Function
    
    


Sub ModifyContinuousChainage()
    For Each Object In ThisDrawing.ModelSpace
        If Object.EntityName = "AcDbBlockReference" Then
            attribs = Object.GetAttributes
            For Each att In attribs
                Select Case (LCase(att.TagString))
                Case LCase("ContinousChainageK")
                    att.TextString = Format(Val(att.TextString) + 900, "0")
                Case Else
                End Select
            Next
        End If
    Next
    ThisDrawing.Regen acAllViewports
End Sub



Sub ModifyContinuousChainage2()
    For Each Object In ThisDrawing.ModelSpace
        If Object.EntityName = "AcDbText" Then
            If InStr(Object.TextString, "+") > 3 Then
                a = InStr(Object.TextString, "+")
                b = Val(Left(Object.TextString, a - 1)) - 900
                c = Len(Object.TextString)
                Object.TextString = Format(b, "0") & Right(Object.TextString, c - a + 1)
            End If
            If Val(Object.TextString) >= 1000 And (Not (InStr(Object.TextString, "+") > 3)) Then
                b = Val(Object.TextString) - 900
                Object.TextString = Format(b, "0")
            End If
        End If
    Next
    ThisDrawing.Regen acAllViewports
End Sub



Sub drawEntiyFromDynamoOutputCSV()
Dim pt1(0 To 2) As Double
Dim pt2(0 To 2) As Double
Dim pt3(0 To 5) As Double
Dim Radius As Double
Dim z As Double
Dim startAngle As Double
Dim SweepAngle As Double
pt1(2) = 0
pt2(2) = 0
pt3(2) = 0
pt3(5) = 0
PI = 3.14159265355879
Open AL_ANSIPath(AL_Dir("Output") & "1.csv") For Input As #1
Do
    Line Input #1, DataStr
    
    Select Case Left(DataStr, 4)
    Case "Line"
        a = InStr(DataStr, "X = ")
        b = InStr(a, DataStr, ",")
        pt1(0) = Val(Mid(DataStr, a + 4, b - a - 4)) / 1000#
        a = InStr(DataStr, "Y = ")
        b = InStr(a, DataStr, ",")
        pt1(1) = Val(Mid(DataStr, a + 4, b - a - 4)) / 1000#
        
        a = InStr(b, DataStr, "X = ")
        b = InStr(a, DataStr, ",")
        pt2(0) = Val(Mid(DataStr, a + 4, b - a - 4)) / 1000#
        a = InStr(b, DataStr, "Y = ")
        b = InStr(a, DataStr, ",")
        pt2(1) = Val(Mid(DataStr, a + 4, b - a - 4)) / 1000#
        ThisDrawing.ModelSpace.AddLine pt1, pt2
    Case "Arc("
        a = InStr(DataStr, "Z = ")
        b = InStr(a, DataStr, ",")
        z = Val(Mid(DataStr, a + 4, b - a - 4))
        a = InStr(DataStr, "CenterPoint = Point(X = ")
        b = InStr(a, DataStr, ",")
        pt1(0) = Val(Mid(DataStr, a + 24, b - a - 24)) / 1000#
        a = InStr(b, DataStr, "Y = ")
        b = InStr(a, DataStr, ",")
        pt1(1) = Val(Mid(DataStr, a + 4, b - a - 4)) / 1000#
        a = InStr(b, DataStr, "Radius = ")
        b = InStr(a, DataStr, ",")
        Radius = Val(Mid(DataStr, a + 9, b - a - 9)) / 1000#
        
        a = InStr(b, DataStr, "StartAngle = ")
        b = InStr(a, DataStr, ",")
        startAngle = Val(Mid(DataStr, a + 13, b - a - 13)) / 180# * PI
        a = InStr(b, DataStr, "SweepAngle = ")
        b = InStr(a, DataStr, ")")
        SweepAngle = Val(Mid(DataStr, a + 13, b - a - 13)) / 180# * PI
        If z > 0 Then
            Set anObj = ThisDrawing.ModelSpace.AddArc(pt1, Radius, startAngle, startAngle + SweepAngle)
        Else
            Set anObj = ThisDrawing.ModelSpace.AddArc(pt1, Radius, 2 * PI - (startAngle + SweepAngle), 2 * PI - startAngle)
        End If
        anObj.color = acBlue
    Case "Curv"
        a = InStr(DataStr, "StartPoint = Point(X = ")
        b = InStr(a, DataStr, ",")
        pt3(0) = Val(Mid(DataStr, a + 23, b - a - 23)) / 1000#
        a = InStr(DataStr, "Y = ")
        b = InStr(a, DataStr, ",")
        pt3(1) = Val(Mid(DataStr, a + 4, b - a - 4)) / 1000#
        
        a = InStr(b, DataStr, "EndPoint = Point(X = ")
        b = InStr(a, DataStr, ",")
        pt3(3) = Val(Mid(DataStr, a + 21, b - a - 21)) / 1000#
        a = InStr(b, DataStr, "Y = ")
        b = InStr(a, DataStr, ",")
        pt3(4) = Val(Mid(DataStr, a + 4, b - a - 4)) / 1000#
        
        
        Set anObj = ThisDrawing.ModelSpace.AddPolyline(pt3)
        Do
            a = InStr(b, DataStr, "EndPoint = Point(X = ")
            If a = 0 Then Exit Do
            b = InStr(a, DataStr, ",")
            pt1(0) = Val(Mid(DataStr, a + 21, b - a - 21)) / 1000#
            a = InStr(b, DataStr, "Y = ")
            b = InStr(a, DataStr, ",")
            pt1(1) = Val(Mid(DataStr, a + 4, b - a - 4)) / 1000#
            anObj.AppendVertex pt1
        Loop
    Case Else
    End Select

Loop Until EOF(1)
Close #1
End Sub


Sub SortTextByPos()
On Error Resume Next
Dim objTxt
Dim objSSet As AcadSelectionSet
Dim gpCode(3) As Integer: Dim dataVal(3) As Variant
Set objSSet = ThisDrawing.SelectionSets.Add("TxtSet")
gpCode(0) = -4
dataVal(0) = "<or"
gpCode(1) = 0
dataVal(1) = "TEXT"
gpCode(2) = 0
dataVal(2) = "MTEXT"
gpCode(3) = -4
dataVal(3) = "or>"
objSSet.SelectOnScreen gpCode, dataVal
If objSSet.Count <> 0 Then
    Dim TxtPnt As Variant
    Dim arTxtPnts() As Variant
    Dim TxtBasePnt(0 To 1) As Double
    Dim iDim As Integer
    iDim = 0
    ReDim Preserve arTxtPnts(objSSet.Count - 1, 2)
    For Each objTxt In objSSet
        If TypeOf objTxt Is AcadMText Then
            TxtPnt = objTxt.InsertionPoint
        ElseIf objTxt.Alignment = acAlignmentLeft Then
            TxtPnt = objTxt.InsertionPoint
        Else
            TxtPnt = objTxt.TextAlignmentPoint
        End If
        TxtBasePnt(0) = TxtPnt(0): TxtBasePnt(1) = TxtPnt(1)
        arTxtPnts(iDim, 0) = TxtPnt(0)
        arTxtPnts(iDim, 1) = TxtPnt(1)
        arTxtPnts(iDim, 2) = objTxt.Handle
        iDim = iDim + 1
    Next
    arTxtPnts = SortArrayByCoords(arTxtPnts)
    Dim arTxtObjs() As AcadEntity
    Dim objSortedSSet As AcadSelectionSet
    ReDim arTxtObjs(UBound(arTxtPnts))
    Set objSortedSSet = ThisDrawing.SelectionSets.Add("SS_Text")
    For i = 0 To UBound(arTxtPnts)
        Set arTxtObjs(i) = ThisDrawing.HandleToObject(arTxtPnts(i, 2))
    Next
    objSortedSSet.AddItems arTxtObjs
 
     '<-- Display values for checking -->
    Dim strOP As String
    For Each objTxt In objSortedSSet
        strOP = strOP & objTxt.TextString & vbCrLf
    Next
    MsgBox strOP
    objSortedSSet.Highlight True
    '<-- End display -->
 
    objSortedSSet.Delete
    objSSet.Delete
End If
If Err.Number <> 0 Then
    MsgBox Err.Description
    Err.Clear
End If
End Sub


Sub direxist()
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not (fso.FolderExists(AL_Dir("Plot"))) Then
        MkDir AL_Dir("Plot")
    End If
End Sub



Sub testLayouts()
'Set a = ThisDrawing.Layouts
'For a = 1 To 200
'    ThisDrawing.Layouts.Add Format(a, "000")
'Next

'For a = 12 To 200 Step 2
'    ThisDrawing.Layouts(Format(a, "000")).Delete
'Next
    Dim insPt(0 To 2) As Double
    insPt(0) = 0: insPt(1) = 0: insPt(2) = 0
    ThisDrawing.Layouts("002").Block.InsertBlock insPt, AL_Name("block.frameCF611"), 1, 1, 1, 0

    a = Val(ThisDrawing.ActiveLayout.name)
    Set newlayout = ThisDrawing.Layouts.Add(Format(a + 1, "000"))
    newlayout.CopyFrom ThisDrawing.ActiveLayout
    b = 1
    
    ThisDrawing.Layouts("001").Block
End Sub


Public Sub NewLayoutAndNewPVport()
   Dim PSVport As AcadPViewport
   Dim lyt As AcadLayout
   Dim pnt(0 To 2) As Double
   
   ' Create a point to be used for the new paperspace viewport
   pnt(0) = 204.2
   pnt(1) = 130.7
   pnt(2) = 0
   
   ' Create a new layout
   'Set lyt = ThisDrawing.Layouts.Add("001")
    
   ' If a layout named "Test1" already exists comment out
   ' the line above and uncomment this line.
   Set lyt = ThisDrawing.Layouts("001")
   
   ' Make lyt created above the active layout
   ThisDrawing.ActiveLayout = lyt
   
   ' Create a new paper space viewport notice that you use
   ' the Paperspace property of this drawing. The Paperspace
   ' property references the active layout
   Set PSVport = ThisDrawing.PaperSpace.AddPViewport(pnt, 300, 240)
   
   ' Make sure the Viewport is displayed and on
   PSVport.Display (True)
   PSVport.ViewportOn = True

   ' Before making a pViewport active the mspace property needs
   ' to be True for a floating viewport
   ThisDrawing.MSpace = True
   ThisDrawing.ActivePViewport = PSVport
   Dim retPt As Variant
   Dim centerPt(0 To 2) As Double
   
    retPt = ThisDrawing.Views.Item("001").center
    centerPt(0) = retPt(0)
    centerPt(1) = retPt(1)
    centerPt(2) = 0
   ZoomCenter centerPt, ThisDrawing.Views.Item("001").height
   
   ThisDrawing.Regen acActiveViewport
    ThisDrawing.MSpace = False
 
End Sub



Sub Test_SetView()
    ' This example creates a new view.
    ' It then changes the active viewport to
    ' the newly created view.
    
    ' Create a new view
    Dim viewObj As AcadView
    Set viewObj = ThisDrawing.Views.Item("001")
    
    ' Set the view characteristics
    viewObj.center(0) = 374: viewObj.center(1) = 313
    viewObj.width = 450
    viewObj.height = 354
    
    ' Get the current active viewport
    Dim viewportObj As AcadPViewport
    Set viewportObj = ThisDrawing.ActivePViewport
    MsgBox "Change to the saved view.", , "SetView Example"
       
    ' Set the view in the viewport
    viewportObj.SetView viewObj
    ThisDrawing.ActiveViewport = viewportObj
        
    ThisDrawing.Regen True
    
End Sub

Public Sub CopyFromLayout()
    Dim oLayoutCopy As AcadLayout
    Dim oLayout As AcadLayout
    Dim objCollection() As Object
    Dim n
    Set oLayoutCopy = ThisDrawing.Layouts.Add("002") ' <---> 'ThisDrawing.Layouts.Add(RSCheck.Fields ("Object_ID"))
    Set oLayout = ThisDrawing.Layouts.Item("001")
    ThisDrawing.ActiveLayout = oLayoutCopy '<-- for the fast work
    With oLayout.Block
        If .Count > 0 Then
            For n = 0 To .Count - 1
                .Item(n).Delete
            Next
        End If
    End With
    With oLayout.Block
        If .Count > 0 Then
            ReDim objCollection(0 To .Count - 1)
            For n = 0 To .Count - 1
                Set objCollection(n) = .Item(n)
            Next
            ThisDrawing.CopyObjects objCollection, oLayoutCopy.Block
        End If
    End With
    oLayoutCopy.CopyFrom oLayout '<-- to copy other things from "Basis": plot settings, etc
End Sub


Sub testLayoutCopy()
    For a = 3 To 10
        ThisDrawing.SendCommand "_layout" & vbCr & "C" & vbCr & Format(a - 1, "000") & vbCr & Format(a, "000") & vbCr
    Next
End Sub

Sub testLayoutDel()
    For a = 3 To 203
        ThisDrawing.Layouts(Format(a, "000")).Delete
    Next
End Sub

Sub testviewinLayout()
For Each v In ThisDrawing.Layouts
    Set q = v.center
Next
End Sub

Sub InsertPng()
    Dim pt1(0 To 2) As Double
    pt1(0) = 268750
    pt1(1) = 2756650
    pt1(2) = 0
    SN = 1
    For a = 1 To 10
        For b = 1 To 8
        pt1(0) = 268750 + (b - 1) * 2000
        pt1(1) = 2756650 + (a - 1) * 2000
            Set anObj = ThisDrawing.ModelSpace.AddRaster(AL_Dir("Output") & "Maps\" + Format(SN, "00") + ".png", pt1, 2000, 0)
            SN = SN + 1
        Next
    Next
End Sub


Sub TestReDim()
Dim b
For a = 1 To 10
    ReDim b(1 To a)
    b(a) = a
Next

End Sub

Sub testBoolean()
Dim a, b, R, arr(1 To 4, 1 To 5)
R = 900
arr(1, 1) = 0: arr(1, 2) = 0: arr(1, 3) = 8805: arr(1, 4) = 800: arr(1, 5) = 750
arr(2, 1) = 450: arr(2, 2) = 8804: arr(2, 3) = 60: arr(2, 4) = 800: arr(2, 5) = 675
arr(3, 1) = 150: arr(3, 2) = 8804: arr(3, 3) = 60: arr(3, 4) = 450: arr(3, 5) = 600
arr(4, 1) = 0: arr(4, 2) = 0: arr(4, 3) = 60: arr(4, 4) = 150: arr(4, 5) = 525

For i = 1 To 4
    
    a = a + Abs(compare(R, arr(i, 2), arr(i, 1)) And compare(R, arr(i, 3), arr(i, 4))) * arr(i, 5)
    
Next
End Sub

Function compare(R, GL, Radius) As Boolean
    Select Case (GL)
        Case 0
            compare = True
        Case 60
            compare = (R < Radius)
        Case 62
            compare = (R > Radius)
        Case 8804
            compare = (R <= Radius)
        Case 8805
            compare = (R >= Radius)
    End Select

End Function


Sub datatest()
Dim a(1 To 5)
Read a
Data 1, 2, 3, 4, 5
End Sub


Sub HermitSpline()
    Dim t As Double, pts(0 To 26 * 3 - 1) As Double, n1(0 To 2) As Double, n2(0 To 2) As Double
    Dim plineObj As Acad3DPolyline

        p1 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.p1Point"))
        m1 = ThisDrawing.Utility.GetPoint(p1, NL & AL_T("prm.m1Point"))
    
        p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.p2Point"))
        m2 = ThisDrawing.Utility.GetPoint(p2, NL & AL_T("prm.m2Point"))
        
        n1(0) = m1(0) - p1(0)
        n1(1) = m1(1) - p1(1)
        n1(2) = m1(2) - p1(2)

        n2(0) = m2(0) - p2(0)
        n2(1) = m2(1) - p2(1)
        n2(2) = m2(2) - p2(2)
        
        'For j = 167 To 167
        'j = 165.68542
        j = 25
        
            m1(0) = n1(0) * j / 15#
            m1(1) = n1(1) * j / 15#
            m1(2) = n1(2) * j / 15#
    
            m2(0) = n2(0) * j / 15#
            m2(1) = n2(1) * j / 15#
            m2(2) = n2(2) * j / 15#
        
            For i = 0 To 25
                t = i * 1 / 25#
                pts(0 + 3 * i) = p1(0) * h00(t) + m1(0) * h10(t) + p2(0) * h01(t) + m2(0) * h11(t)
                pts(1 + 3 * i) = p1(1) * h00(t) + m1(1) * h10(t) + p2(1) * h01(t) + m2(1) * h11(t)
                pts(2 + 3 * i) = p1(2) * h00(t) + m1(2) * h10(t) + p2(2) * h01(t) + m2(2) * h11(t)
            Next
        
            Set plineObj = ThisDrawing.ModelSpace.Add3DPoly(pts)
            
            plineObj.color = acRed + j
        
        'Next
        
End Sub

Function h00(t As Double)
    h00 = (1 + 2 * t) * (1 - t) ^ 2
End Function

Function h10(t As Double)
    h10 = t * (1 - t) ^ 2
End Function

Function h01(t As Double)
    h01 = (t ^ 2) * (3 - 2 * t)
End Function

Function h11(t As Double)
    h11 = (t ^ 2) * (t - 1)
End Function

Public Sub echoTest()
    ThisDrawing.Utility.Prompt "Hello, world!"
    a = 1
End Sub


Sub excelTest()
    'Call Shell("""" & "Excel" & """ """ & AL_Dir("Program") & "BasePlateSpacingRules.xlsm" & """", vbNormalFocus)
    'Call AL_OpenWithShell(AL_Dir("Program") & "BasePlateSpacingRules.xlsm")
    Dim xlObj As Object
    Set xlObj = GetObject(, "Excel.Application")
    a = 0
End Sub

Sub Example_AttachToolbarToFlyout()
    ' This example uses MenuGroups to obtain a reference to the AutoCAD main menu.
    ' It then creates a new Toolbar(TestMenu) with a Toolbar button that will act
    ' as a flyout.  It then sets the Flyout menu to an existing Toolbar menu.
    ' The Toolbar will automatically be displayed and will display the UCS menu
    ' as a flyout.
        
    Dim currMenuGroup As AcadMenuGroup
    Dim newToolbar As AcadToolbar, newToolBarFlyoutButton As AcadToolbarItem
    
    On Error GoTo ERRORTRAP
    
    ' Use MenuGroups property to obtain reference to main AutoCAD menu
    Set currMenuGroup = ThisDrawing.Application.MenuGroups.Item("ACAD")
    
    ' Create a new Toolbar in this group
    Set newToolbar = currMenuGroup.Toolbars.Add("TestMenu")
    
    ' Add new button to TestMenu that will link to the Flyout menu
    '
    ' * NOTE: Set the macro name to the name of the flyout toolbar because
    ' setting it to an empty string causes an error.  The paremeter
    ' is actually ignored when the style is flyout, but must have any value other than "".
    Set newToolBarFlyoutButton = newToolbar.AddToolbarButton(newToolbar.Count + 1, "Flyout", "Flyout", "UCS", True)
    
    ' Link the existing toolbar "UCS" as the flyout for the new toolbar button
    '
    ' * NOTE: To change the flyout, simply change the MenuGroup and Toolbar name below
    newToolBarFlyoutButton.AttachToolbarToFlyout "ACAD", "UCS"
   
    MsgBox "A new Toolbar with a flyout has been added to the AutoCAD menu system!"
    
    Exit Sub

ERRORTRAP:
    MsgBox "The following error has occurred: " & Err.Description
End Sub

Sub tt1()
    a = UCase("1")
End Sub
Sub tt()
    'SaveSetting "AlignmentTools", "InsertBlock", "Block1", "D5"
     bits = 128  'Allow user to input "Enter"
    Block1 = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="Block1", Default:="D5")
    Block2 = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="Block2", Default:="DST5")
    BlockDF = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="BlockDF", Default:="PLD1")
    BlockSplice = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="BlockSplice", Default:="S1")
    LR = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="LR", Default:="-1")
    bIncrease = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="bIncrease", Default:="1")
    Interval = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="Interval", Default:="2.9")
    CurrentBlock = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="CurrentBlock", Default:="D5")
    bAlter = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="bAlter", Default:="True")
keywordList = "(V) (S) (1) (2) (3) (4) (L) (R) (A) (D) " & _
                "(J) (K) (N) (Y) (P) (Q) (I) (F) (H) " & _
                "(B) (T) (E) (C) (U) (X)"
        On Error Resume Next
        ThisDrawing.Utility.InitializeUserInput bits, AL_Keywords(keywordList)
        p1 = ThisDrawing.Utility.GetPoint(, AL_Prompt(vbLf & AL_T("prm.point2") & _
                               AL_T("txt.vViewSettingsSSelect") & _
                               AL_T("txt.lLeftRRightA") & Block1 & _
                               AL_T("txt.kSetCurrentBlockTo") & Block2 & _
                               AL_T("txt.nNoAlternateYAlternate") & _
                               AL_T("txt.tPlaceUpToE") & CurrentBlock & _
                               AL_T("txt.uUndoXExitEnter")))
        If Err Then
             If AL_IsKeywordError() Then
             ' One of the keywords was entered
                 Dim inputString As String
                 Err.Clear
                 inputString = ThisDrawing.Utility.GetInput
             End If
        End If

End Sub

Sub CallLispFunction()
'CallLispFunction()
'(defun AddTwoNumbers (a b)
'  (setvar "USERR1" (+ a b))
')

    Dim result As Double
    
    ' Call the AutoLISP function with parameters (e.g., 5 and 3)
    ThisDrawing.SendCommand "(AddTwoNumbers 5 3)" & vbCr
    
    ' Wait for the AutoLISP code to execute
    ThisDrawing.SendCommand "delay 1000" & vbCr

    ' Retrieve the result from the system variable 'USERR1'
    result = ThisDrawing.GetVariable("USERR1")
    
    ' Display the result
    MsgBox "The result from AutoLISP is: " & result

End Sub

Sub CallLispReturnStringWithoutDelay()

    Dim result As String
    Dim lispComplete As Double
    
    ' Reset the flag to 0 (AutoLISP will set it to 1 when done)
    ThisDrawing.SetVariable "USERR1", 0
    
    ' Call the AutoLISP function
    ThisDrawing.SendCommand "(c:ProcessOptions)" & vbCr
    
    ' Loop until AutoLISP sets USERR1 to 1
    Do
        ' Check the value of USERR1 (flag)
        lispComplete = ThisDrawing.GetVariable("USERR1")
        DoEvents  ' Yield control back to the system to allow other processes
    Loop Until lispComplete = 1
    
    ' Once USERR1 is 1, get the result stored in USERS1
    result = ThisDrawing.GetVariable("USERS1")
    
    ' Display the result
    MsgBox "The string result from AutoLISP is: " & result

End Sub


Sub activateBatExecution()
    PreviousExecutions = GetSetting("AlignmentTools", "VersionControl", "Executed", "000")
    SaveSetting "AlignmentTools", "VersionControl", "Executed", "000" 'Format(Val(PreviousExecutions) + 1, "000")
End Sub
