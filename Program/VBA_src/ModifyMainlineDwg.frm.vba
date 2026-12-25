Dim Ha(0 To 500) As AlignmentData
Dim VA(700) As VerticalAlignment
Dim VA1(700) As VerticalAlignment
Dim PVINO(700) As String
Dim mypath, Myname
Dim HAQuantity As Integer       'Number of horizontal alignment records
Dim VAQuantity As Integer       'Number of horizontal alignment records
Dim VA1Quantity As Integer       'Number of horizontal alignment records
Dim CurrentIndex As Integer
Dim pt1(0 To 2) As Double
Dim pt2(0 To 2) As Double
Dim pt3(0 To 2) As Double
Dim Pt4(0 To 2) As Double
Dim Pt5(0 To 2) As Double
Dim OriginPoint(0 To 2) As Double
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim chainagearray(0 To 200, 0 To 2) As Double
Dim layerarray(0 To 200) As String

Private Sub ComboBox1_Change()
If ComboBox1.MatchFound Then
    loadVAD
Else
    MsgBox AL_T("msg.thisAlignmentFileDoesNot")
    ComboBox1.ListIndex = 1
End If
End Sub

Private Sub ComboBox3_Change()
If ComboBox3.MatchFound Then
    loadAD
Else
    MsgBox AL_T("msg.thisAlignmentFileDoesNot")
    ComboBox3.ListIndex = 1
End If
End Sub

Private Sub ComboBox4_Change()
If ComboBox4.MatchFound Then
    loadVA1D
Else
    MsgBox AL_T("msg.thisAlignmentFileDoesNot")
    ComboBox4.ListIndex = 1
End If
End Sub

Private Sub CommandButton1_Click()
    Dim sFilter As String
    'set the filter: show text files and all the files
    sFilter = "AutoCAD Drawing (*.dwg)|*.dwg"
    'let the user select a file, ensuring that it exists
    RetVal = ShowOpenFileDialog(AL_T("txt.selectTheFileToOpen"), sFilter, "dwg", _
  "", OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST Or OFN_ALLOWMULTISELECT Or OFN_EXPLORER)
    If RetVal <> "" Then
        b = InStr(RetVal, vbNullChar)
        dirpath = Left$(RetVal, b - 1)
        RetVal = Mid$(RetVal, b + 1)
        Do
            b = InStr(RetVal, vbNullChar)
            If b = 1 Then
                ListBox1.AddItem dirpath
                Exit Do
            End If
            fname = Left$(RetVal, b - 1)
            RetVal = Mid$(RetVal, b + 1)
            ListBox1.AddItem dirpath + "\" + fname
        Loop Until InStr(RetVal, vbNullChar) = 1
    End If
End Sub

Private Sub CommandButton10_Click()
Me.Hide
For a = Val(TextBox1.Text) - 1 To ListBox1.ListCount - 1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)
    
    Call CommandButton13_Click
    Call CommandButton14_Click
    Call DwgRevDescription
    
ThisDrawing.Regen acAllViewports
        
    ThisDrawing.Save
    
    ThisDrawing.Close True
    
    ListBox1.Selected(a) = False
Open AL_ANSIPath(ProgramPath + "\ini\printdwg.ini") For Output As #1
    TextBox1.Text = a + 1
    Print #1, a + 2
    Print #1, ComboBox1.Text
Close #1
Next
Me.show
End Sub

'Chainage of the sheet
Function DwgStartChainage()

    Select Case Mid(ThisDrawing.name, 14, 1)
    Case "4"
        BaseChainage = 170400
    Case "5"
        BaseChainage = 275000
    Case Else
        MsgBox AL_T("msg.theDrawingNumberFormatIs")
    End Select
    
    DwgStartChainage = BaseChainage + (Val(Mid(ThisDrawing.name, 15, 3)) - 1) * 300
End Function

Private Sub CommandButton12_Click()
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\dwglist.txt") For Output As #1
For a = 0 To ListBox1.ListCount - 1
        Print #1, ListBox1.List(a)
Next
Close #1
End Sub

Private Sub CommandButton13_Click()
Dim CLpt(0 To 902) As Double
    StartChainage = DwgStartChainage()
For a = StartChainage To StartChainage + 300 Step 1
    Call CalXYA(a, CalHOffset(a), RetEast, RetNorth, RetAzimuth)
    CLpt((a - StartChainage) * 3 + 0) = RetEast
    CLpt((a - StartChainage) * 3 + 1) = RetNorth
    CLpt((a - StartChainage) * 3 + 2) = 0
Next

'delete rail and CL
For Each lineelement In ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.Layer
    Case "18", "30"
        lineelement.Erase
    Case Else
    End Select
Next

'draw new line
Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).AddPolyline(CLpt)
With anObj
    .color = acBlue
    .Layer = "29"
    .Linetype = "CENTER"
    .LinetypeScale = 0.015
    .LinetypeGeneration = True
End With

Dim offsetObj As Variant
offsetObj = anObj.Offset(2.25)
With offsetObj(0)
    .color = acGreen
    .Layer = "30"
    .Linetype = "CENTER"
    .LinetypeScale = 0.01
    .LinetypeGeneration = True
End With

offsetObj = anObj.Offset(2.25 + 0.7175)
With offsetObj(0)
    .color = acWhite
    .Layer = "18"
    .Linetype = "CONTINUOUS"
End With

offsetObj = anObj.Offset(2.25 - 0.7175)
With offsetObj(0)
    .color = acWhite
    .Layer = "18"
    .Linetype = "CONTINUOUS"
End With

offsetObj = anObj.Offset(-2.25)
With offsetObj(0)
    .color = acGreen
    .Layer = "30"
    .Linetype = "CENTER"
    .LinetypeScale = 0.01
    .LinetypeGeneration = True
End With

offsetObj = anObj.Offset(-2.25 + 0.7175)
With offsetObj(0)
    .color = acWhite
    .Layer = "18"
    .Linetype = "CONTINUOUS"
End With

offsetObj = anObj.Offset(-2.25 - 0.7175)
With offsetObj(0)
    .color = acWhite
    .Layer = "18"
    .Linetype = "CONTINUOUS"
End With

' Insert HIP Marking
            a = 0
            If Val(VA(a).Chainage) >= StartChainage And Val(VA(a).Chainage) <= StartChainage + 300 Then
                Call CalXYA(Val(VA(a).Chainage), 0, pt1(0), pt1(1), RetAzimuth)
                insertionAng = WorksheetFunction.Radians(90 - RetAzimuth)
                Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt1, AL_Dir("Blocks") & "HIPpt1.dwg", 1, 1, 1, insertionAng)
                anObj.color = acGreen
                anObj.Layer = "33"
                
                attribs = anObj.GetAttributes
                Set attref = attribs(0)
                attref.TextString = "HIP " + Format(Val(VA(a).Chainage), "0+000.00000")
                Set attref = attribs(1)
                attref.TextString = "SHIFT=" + Format(Val(VA(a).Elevation), "0.000")
                Set attref = attribs(2)
                If Val(VA(a).KValue) = 0 Then
                    attref.TextString = "R=N/A"
                Else
                    attref.TextString = "R=" + Trim(Format(Abs(Val(VA(a).KValue)) * 100, "0.000"))
                End If
                
                Call CalXYA(Val(VA(a).Chainage), 0, pt1(0), pt1(1), RetAzimuth)
                Call CalXYA(Val(VA(a).Chainage), 15.8, pt2(0), pt2(1), RetAzimuth)
                insertionAng = WorksheetFunction.Radians(90 - RetAzimuth)
                Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).AddLine(pt1, pt2)
                anObj.color = acGreen
                anObj.Layer = "33"
                Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).AddCircle(pt1, 0.6)
                anObj.color = acRed
                anObj.Layer = "33"
            End If
            a = VAQuantity - 1
            If Val(VA(a).Chainage) >= StartChainage And Val(VA(a).Chainage) <= StartChainage + 300 Then
                Call CalXYA(Val(VA(a).Chainage), 0, pt1(0), pt1(1), RetAzimuth)
                insertionAng = WorksheetFunction.Radians(90 - RetAzimuth)
                Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt1, AL_Dir("Blocks") & "HIPpt1.dwg", 1, 1, 1, insertionAng)
                anObj.color = acGreen
                anObj.Layer = "33"
                
                attribs = anObj.GetAttributes
                Set attref = attribs(0)
                attref.TextString = "HIP " + Format(Val(VA(a).Chainage), "0+000.00000")
                Set attref = attribs(1)
                attref.TextString = "SHIFT=" + Format(Val(VA(a).Elevation), "0.000")
                Set attref = attribs(2)
                If Val(VA(a).KValue) = 0 Then
                    attref.TextString = "R=N/A"
                Else
                    attref.TextString = "R=" + Trim(Format(Abs(Val(VA(a).KValue)) * 100, "0"))
                End If
                
                Call CalXYA(Val(VA(a).Chainage), 0, pt1(0), pt1(1), RetAzimuth)
                Call CalXYA(Val(VA(a).Chainage), 15.8, pt2(0), pt2(1), RetAzimuth)
                insertionAng = WorksheetFunction.Radians(90 - RetAzimuth)
                Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).AddLine(pt1, pt2)
                anObj.color = acGreen
                anObj.Layer = "33"
                Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).AddCircle(pt1, 0.6)
                anObj.color = acRed
                anObj.Layer = "33"
            End If

        For a = 2 To VAQuantity - 1 Step 3
            If Val(VA(a).Chainage) >= StartChainage And Val(VA(a).Chainage) <= StartChainage + 300 Then
                Call CalXYA(Val(VA(a).Chainage), 0, pt1(0), pt1(1), RetAzimuth)
                insertionAng = WorksheetFunction.Radians(90 - RetAzimuth)
                Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt1, AL_Dir("Blocks") & "HIPpt1.dwg", 1, 1, 1, insertionAng)
                anObj.color = acGreen
                anObj.Layer = "33"
                
                attribs = anObj.GetAttributes
                Set attref = attribs(0)
                attref.TextString = "HIP " + Format(Val(VA(a).Chainage), "0+000.00000")
                Set attref = attribs(1)
                attref.TextString = "SHIFT=" + Format(Val(VA(a).eli), "0.000")
                Set attref = attribs(2)
                If Val(VA(a).KValue) = 0 Then
                    attref.TextString = "R=N/A"
                Else
                    attref.TextString = "R=" + Trim(Format(Abs(Val(VA(a).KValue)) * 100, "0.000"))
                End If
                
                Call CalXYA(Val(VA(a).Chainage), 0, pt1(0), pt1(1), RetAzimuth)
                Call CalXYA(Val(VA(a).Chainage), 15.8, pt2(0), pt2(1), RetAzimuth)
                insertionAng = WorksheetFunction.Radians(90 - RetAzimuth)
                Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).AddLine(pt1, pt2)
                anObj.color = acGreen
                anObj.Layer = "33"
                Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).AddCircle(pt1, 0.6)
                anObj.color = acRed
                anObj.Layer = "33"
            End If
        Next

End Sub

Private Sub CommandButton14_Click()
Dim retPt As Variant
Dim CLpt(0 To 902) As Double
    StartChainage = DwgStartChainage()
For a = StartChainage To StartChainage + 300 Step 1
    CLpt((a - StartChainage) * 3 + 0) = a
    CLpt((a - StartChainage) * 3 + 1) = CalElevation(a) * 2.5
    CLpt((a - StartChainage) * 3 + 2) = 0
Next

'Erase the PVI data
For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.Layer
    Case "33", "30"
        lineelement.Erase
    Case Else
    End Select
Next

For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.EntityName
    Case "AcDbText"
        retPt = lineelement.InsertionPoint
        pt1(0) = retPt(0)
        pt1(1) = retPt(1)
        pt1(2) = retPt(2)
        If Abs(CalElevation(pt1(0)) - Val(lineelement.TextString)) < 0.2 Then
         lineelement.Erase
       End If
    Case Else
    End Select
Next

chcounter = 0
For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.EntityName
    Case "AcDbText"
        If Mid(lineelement.TextString, 4, 1) = "+" Then
            retPt = lineelement.InsertionPoint
            chainagearray(chcounter, 0) = Val(Mid(lineelement.TextString, 1, 3) + Mid(lineelement.TextString, 5))
            chainagearray(chcounter, 1) = retPt(0)
            chainagearray(chcounter, 2) = retPt(1) + 24
            layerarray(chcounter) = lineelement.Layer
            chcounter = chcounter + 1
        End If
    'gradient
        If Mid(lineelement.TextString, 1, 8) = "GRADIENT" Then
            retPt = lineelement.InsertionPoint
            pt1(0) = retPt(0)
            pt1(1) = retPt(1)
            pt1(2) = retPt(2)
            
            lineelement.TextString = "GRADIENT = " + Trim(Format(Calgradient(retPt(0)) * 1000, "0.000")) + AL_TO("out.gradientSuffix")
            
        End If
    Case Else
    End Select
Next

For a = 0 To chcounter - 1
    pt1(0) = chainagearray(a, 1)
    pt1(1) = chainagearray(a, 2)
    pt1(2) = 0
    Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText(Format(CalElevation(chainagearray(a, 0)), "0.000"), pt1, 1.75)
        With anObj
            .color = acYellow
            .Layer = layerarray(a)
            .ScaleFactor = 0.75
            .Rotate pt1, WorksheetFunction.PI() / 2
        End With
Next

'Add Vertical curve data
For a = 0 To VA1Quantity - 1
    If Val(VA1(a).Chainage) >= StartChainage And Val(VA1(a).Chainage) <= StartChainage + 300 Then
        pt2(0) = Val(VA1(a).Chainage)
        pt2(1) = -2.25
        pt2(2) = 0
        pt3(0) = pt2(0)
        pt3(1) = Val(VA1(a).Elevation) * 2.5
        pt3(2) = 0
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddLine(pt2, pt3)
        With anObj
            .color = acGreen
            .Layer = "33"
        End With
        Pt4(0) = pt2(0) - 1
        Pt4(1) = pt1(1) - 24
        Pt4(2) = 0
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText(Format(Val(VA1(a).Chainage), "0+000.000"), Pt4, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
            .Rotate Pt4, WorksheetFunction.PI() / 2
        End With
        
        Pt4(0) = pt2(0) - 1
        Pt4(1) = pt1(1)
        Pt4(2) = 0
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText(Format(Val(VA1(a).Elevation), "0.000"), Pt4, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
            .Rotate Pt4, WorksheetFunction.PI() / 2
        End With
        
        Pt5(0) = pt3(0) - 1.73
        Pt5(1) = pt3(1) + 1.96
        Pt5(2) = 0


    Select Case (a Mod 3)
    Case 1 'BVC
        If Abs(Val(VA1(a + 1).KValue)) > 0 Then
                Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt3, "BVC", 1, 1, 1, 0)
                anObj.Layer = "33"
            Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText("BVC", Pt5, 1.75)
            With anObj
                .color = acYellow
                .Layer = "33"
                .ScaleFactor = 0.75
            End With
        End If
    Case 2 'PVI
            Pt5(0) = pt3(0) - 3.77

            Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt3, "PVI", 1, 1, 1, 0)
            anObj.Layer = "33"
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText("PVI(" + PVINO(a) + ")", Pt5, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
        End With
           'add PVI data
        Pt5(0) = pt3(0) - 1
        Pt5(1) = pt1(1) + 56.35
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(Pt5, AL_Dir("Blocks") & "VCdata.dwg", 1, 1, 1, 0)
        anObj.color = acGreen
        anObj.Layer = "33"
        
        attribs = anObj.GetAttributes
        Set attref = attribs(0)
        attref.TextString = "PVI(" + PVINO(a) + ")"
        Set attref = attribs(1)
        attref.TextString = "CH=" + Trim(Format(Val(VA1(a).Chainage), "0+000.000"))
        Set attref = attribs(2)
        attref.TextString = "EL=" + Format(Val(VA1(a).eli), "0.0000")
        Set attref = attribs(3)
        attref.TextString = "LVC=" + Format(Val(VA1(a).LVC), "0.0000")
        Set attref = attribs(4)
        attref.TextString = "R=" + Trim(Format(Val(VA1(a).KValue) * 100, "0"))
        Set attref = attribs(5)
        attref.TextString = "Mo=" + Trim(Format(Val(VA1(a).mo), "0.0000"))
    Case 0 'EVC
        If Abs(Val(VA1(a - 1).KValue)) > 0 Then
                Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt3, "EVC", 1, 1, 1, 0)
                anObj.Layer = "33"
            Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText("EVC", Pt5, 1.75)
            With anObj
                .color = acYellow
                .Layer = "33"
                .ScaleFactor = 0.75
            End With
        End If
    Case Else
    End Select
        anObj.Layer = "33"
    End If
Next


Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddPolyline(CLpt)
With anObj
    .color = acBlue
    .Layer = "30"
    .Linetype = "CONTINUOUS"
    .LinetypeGeneration = True
End With

For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.EntityName
    Case "AcDbLine"
        If lineelement.color = acGreen Then
            retPt = lineelement.StartPoint
            pt1(0) = retPt(0)
            pt1(1) = retPt(1)
            pt1(2) = retPt(2)
            retPt = lineelement.EndPoint
            pt2(0) = retPt(0)
            pt2(1) = retPt(1)
            pt2(2) = retPt(2)
            If Abs(pt1(0) - pt2(0)) < 0.0001 Then
                If Abs(CalElevation(pt1(0)) * 2.5 - pt1(1)) < 0.2 Then
                    pt1(1) = CalElevation(pt1(0)) * 2.5
                    lineelement.StartPoint = pt1
                End If
                If Abs(CalElevation(pt1(0)) * 2.5 - pt2(1)) < 0.2 Then
                    pt2(1) = CalElevation(pt1(0)) * 2.5
                    lineelement.EndPoint = pt2
                End If
            End If
        End If
    Case Else
    End Select
Next


End Sub

Private Sub CommandButton15_Click()
Dim retPt As Variant
Dim CLpt(0 To 902) As Double
    StartChainage = DwgStartChainage()
For a = StartChainage To StartChainage + 300 Step 1
    CLpt((a - StartChainage) * 3 + 0) = a
    CLpt((a - StartChainage) * 3 + 1) = CalElevation(a) * 2.5
    CLpt((a - StartChainage) * 3 + 2) = 0
Next

bFoundBlock = False
For Each Belement In ThisDrawing.Blocks
    If Belement.name = "V" + Mid(ThisDrawing.name, 15, 3) Then
        bFoundBlock = True
        Exit For
    End If
Next

If Not bFoundBlock Then
   Exit Sub
End If

'Erase the PVI data
For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.Layer
    Case "33", "30"
        lineelement.Erase
    Case Else
    End Select
Next

For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.EntityName
    Case "AcDbText"
        retPt = lineelement.InsertionPoint
        pt1(0) = retPt(0)
        pt1(1) = retPt(1)
        pt1(2) = retPt(2)
        If Abs(CalElevation(pt1(0)) - Val(lineelement.TextString)) < 1 Then
         lineelement.Erase
       End If
    Case Else
    End Select
Next

chcounter = 0
For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.EntityName
    Case "AcDbText"
        If Mid(lineelement.TextString, 4, 1) = "+" Then
            retPt = lineelement.InsertionPoint
            chainagearray(chcounter, 0) = Val(Mid(lineelement.TextString, 1, 3) + Mid(lineelement.TextString, 5))
            chainagearray(chcounter, 1) = retPt(0)
            chainagearray(chcounter, 2) = retPt(1) + 24
            layerarray(chcounter) = lineelement.Layer
            chcounter = chcounter + 1
        End If
    'gradient
        If Mid(lineelement.TextString, 1, 8) = "GRADIENT" Then
            retPt = lineelement.InsertionPoint
            pt1(0) = retPt(0)
            pt1(1) = retPt(1)
            pt1(2) = retPt(2)
            
            gvalue = "GRADIENT = " + Trim(Format(Calgradient(retPt(0)) * 1000, "0.000")) + AL_TO("out.gradientSuffix")
            If gvalue <> lineelement.TextString Then
                lineelement.TextString = gvalue
                'add cloud
                Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, AL_Dir("Blocks") & "gradient cloud.dwg", 1, 1, 1, 0)
                anObj.Layer = "60"
            End If
        End If
    Case Else
    End Select
Next

For a = 0 To chcounter - 1
    pt1(0) = chainagearray(a, 1)
    pt1(1) = chainagearray(a, 2)
    pt1(2) = 0
    Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText(Format(CalElevation(chainagearray(a, 0)), "0.000"), pt1, 1.75)
        With anObj
            .color = acYellow
            .Layer = layerarray(a)
            .ScaleFactor = 0.75
            .Rotate pt1, WorksheetFunction.PI() / 2
        End With
Next

'Add Vertical curve data
'check layer "33" exist
For Each clayer In ThisDrawing.Layers
    If clayer.name = "33" Then
        BFOUND = 1
        Exit For
    End If
Next
' if not found create layer "61"
If Not BFOUND Then
    ThisDrawing.Layers.Add "33"
End If

ThisDrawing.ActiveTextStyle = ThisDrawing.TextStyles("romans")

For a = 0 To VA1Quantity - 1
    If Val(VA1(a).Chainage) >= StartChainage And Val(VA1(a).Chainage) <= StartChainage + 300 Then
        pt2(0) = Val(VA1(a).Chainage)
        pt2(1) = -2.25
        pt2(2) = 0
        pt3(0) = pt2(0)
        pt3(1) = Val(VA1(a).Elevation) * 2.5
        pt3(2) = 0
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddLine(pt2, pt3)
        With anObj
            .color = acGreen
            .Layer = "33"
        End With
        Pt4(0) = pt2(0) - 1
        Pt4(1) = pt1(1) - 24
        Pt4(2) = 0
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText(Format(Val(VA1(a).Chainage), "0+000.000"), Pt4, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
            .Rotate Pt4, WorksheetFunction.PI() / 2
        End With
        
        Pt4(0) = pt2(0) - 1
        Pt4(1) = pt1(1)
        Pt4(2) = 0
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText(Format(Val(VA1(a).Elevation), "0.000"), Pt4, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
            .Rotate Pt4, WorksheetFunction.PI() / 2
        End With
        
        Pt5(0) = pt3(0) - 1.73
        Pt5(1) = pt3(1) + 1.96
        Pt5(2) = 0


    Select Case (a Mod 3)
    Case 1 'BVC
    If Abs(Val(VA1(a + 1).KValue)) > 0 Then
            Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt3, AL_Dir("Blocks") & "BVC.dwg", 1, 1, 1, 0)
            anObj.Layer = "33"
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText("BVC", Pt5, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
        End With
    End If
    Case 2 'PVI
            Pt5(0) = pt3(0) - 3.77

            Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt3, AL_Dir("Blocks") & "PVI.dwg", 1, 1, 1, 0)
            anObj.Layer = "33"
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText("PVI(" + PVINO(a) + ")", Pt5, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
        End With
           'add PVI data
        Pt5(0) = pt3(0) - 1
        Pt5(1) = pt1(1) + 56.35 + 75
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(Pt5, AL_Dir("Blocks") & "VCdata.dwg", 1, 1, 1, 0)
        anObj.color = acGreen
        anObj.Layer = "33"
        
        attribs = anObj.GetAttributes
        Set attref = attribs(0)
        attref.TextString = "PVI(" + PVINO(a) + ")"
        Set attref = attribs(1)
        attref.TextString = "CH=" + Trim(Format(Val(VA1(a).Chainage), "0+000.000"))
        Set attref = attribs(2)
        attref.TextString = "EL=" + Format(Val(VA1(a).eli), "0.0000")
        Set attref = attribs(3)
        attref.TextString = "LVC=" + Format(Val(VA1(a).LVC), "0.0000")
        Set attref = attribs(4)
        attref.TextString = "R=" + Trim(Format(Val(VA1(a).KValue) * 100, "0"))
        Set attref = attribs(5)
        attref.TextString = "Mo=" + Trim(Format(Val(VA1(a).mo), "0.0000"))
    Case 0 'EVC
    If Abs(Val(VA1(a - 1).KValue)) > 0 Then
            Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt3, AL_Dir("Blocks") & "EVC.dwg", 1, 1, 1, 0)
            anObj.Layer = "33"
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText("EVC", Pt5, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
        End With
    End If
    Case Else
    End Select
        anObj.Layer = "33"
    End If
Next


Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddPolyline(CLpt)
With anObj
    .color = acBlue
    .Layer = "30"
    .Linetype = "CONTINUOUS"
    .LinetypeGeneration = True
End With

For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.EntityName
    Case "AcDbLine"
        If lineelement.color = acGreen Then
            retPt = lineelement.StartPoint
            pt1(0) = retPt(0)
            pt1(1) = retPt(1)
            pt1(2) = retPt(2)
            retPt = lineelement.EndPoint
            pt2(0) = retPt(0)
            pt2(1) = retPt(1)
            pt2(2) = retPt(2)
            If Abs(pt1(0) - pt2(0)) < 0.0001 Then
                If Abs(CalElevation(pt1(0)) * 2.5 - pt1(1)) < 2 Then
                    pt1(1) = CalElevation(pt1(0)) * 2.5
                    lineelement.StartPoint = pt1
                End If
                If Abs(CalElevation(pt1(0)) * 2.5 - pt2(1)) < 2 Then
                    pt2(1) = CalElevation(pt1(0)) * 2.5
                    lineelement.EndPoint = pt2
                End If
            End If
        End If
    Case Else
    End Select
Next

'Cloud layer control
    Call test8
    
'Revision control
    Call DwgRevDescription
    
'File name control
    Call test7
End Sub

Private Sub CommandButton16_Click()
Me.Hide
For a = Val(TextBox1.Text) - 1 To ListBox1.ListCount - 1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)
    
    Call CommandButton15_Click
    ThisDrawing.Close False
    
    ListBox1.Selected(a) = False
Open AL_ANSIPath(ProgramPath + "\ini\printdwg.ini") For Output As #1
    TextBox1.Text = a + 1
    Print #1, a + 2
    Print #1, ComboBox1.Text
Close #1
Next
Me.show

End Sub

Private Sub CommandButton17_Click()
Dim retPt As Variant
Dim CLpt(0 To 902) As Double
    StartChainage = DwgStartChainage()
For a = StartChainage To StartChainage + 300 Step 1
    CLpt((a - StartChainage) * 3 + 0) = a
    CLpt((a - StartChainage) * 3 + 1) = CalElevation(a) * 2.5
    CLpt((a - StartChainage) * 3 + 2) = 0
Next

bFoundBlock = False
For Each Belement In ThisDrawing.Blocks
    If Belement.name = "V" + Mid(ThisDrawing.name, 15, 3) Then
        bFoundBlock = True
        Exit For
    End If
Next

If Not bFoundBlock Then
   Exit Sub
End If

'Erase the PVI data
For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.Layer
    Case "33", "30"
        lineelement.Erase
    Case Else
    End Select
Next

For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.EntityName
    Case "AcDbText"
        retPt = lineelement.InsertionPoint
        pt1(0) = retPt(0)
        pt1(1) = retPt(1)
        pt1(2) = retPt(2)
        If Abs(CalElevation(pt1(0)) - Val(lineelement.TextString)) < 1 Then
         lineelement.Erase
       End If
    Case Else
    End Select
Next

chcounter = 0
For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.EntityName
    Case "AcDbText"
        If Mid(lineelement.TextString, 4, 1) = "+" Then
            retPt = lineelement.InsertionPoint
            chainagearray(chcounter, 0) = Val(Mid(lineelement.TextString, 1, 3) + Mid(lineelement.TextString, 5))
            chainagearray(chcounter, 1) = retPt(0)
            chainagearray(chcounter, 2) = retPt(1) + 24
            layerarray(chcounter) = lineelement.Layer
            chcounter = chcounter + 1
        End If
    'gradient
        If Mid(lineelement.TextString, 1, 8) = "GRADIENT" Then
            retPt = lineelement.InsertionPoint
            pt1(0) = retPt(0)
            pt1(1) = retPt(1)
            pt1(2) = retPt(2)
            
            gvalue = "GRADIENT = " + Trim(Format(Calgradient(retPt(0)) * 1000, "0.000")) + AL_TO("out.gradientSuffix")
            If gvalue <> lineelement.TextString Then
                lineelement.TextString = gvalue
                'add cloud
                Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, AL_Dir("Blocks") & "gradient cloud.dwg", 1, 1, 1, 0)
                anObj.Layer = "60"
            End If
        End If
    Case Else
    End Select
Next

For a = 0 To chcounter - 1
    pt1(0) = chainagearray(a, 1)
    pt1(1) = chainagearray(a, 2)
    pt1(2) = 0
    Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText(Format(CalElevation(chainagearray(a, 0)), "0.000"), pt1, 1.75)
        With anObj
            .color = acYellow
            .Layer = layerarray(a)
            .ScaleFactor = 0.75
            .Rotate pt1, WorksheetFunction.PI() / 2
        End With
Next

'Add Vertical curve data
'check layer "33" exist
For Each clayer In ThisDrawing.Layers
    If clayer.name = "33" Then
        BFOUND = 1
        Exit For
    End If
Next
' if not found create layer "61"
If Not BFOUND Then
    ThisDrawing.Layers.Add "33"
End If

For a = 0 To VA1Quantity - 1
    If Val(VA1(a).Chainage) >= StartChainage And Val(VA1(a).Chainage) <= StartChainage + 300 Then
        pt2(0) = Val(VA1(a).Chainage)
        pt2(1) = -2.25
        pt2(2) = 0
        pt3(0) = pt2(0)
        pt3(1) = Val(VA1(a).Elevation) * 2.5
        pt3(2) = 0
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddLine(pt2, pt3)
        With anObj
            .color = acGreen
            .Layer = "33"
        End With
        Pt4(0) = pt2(0) - 1
        Pt4(1) = pt1(1) - 24
        Pt4(2) = 0
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText(Format(Val(VA1(a).Chainage), "0+000.000"), Pt4, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
            .Rotate Pt4, WorksheetFunction.PI() / 2
        End With
        'add chainage cloud
        Set anObj = ThisDrawing.ModelSpace.InsertBlock(Pt4, AL_Dir("Blocks") & "Ch cloud.dwg", 1, 1, 1, 0)
        anObj.Layer = "60"
        
        Pt4(0) = pt2(0) - 1
        Pt4(1) = pt1(1)
        Pt4(2) = 0
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText(Format(Val(VA1(a).Elevation), "0.000"), Pt4, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
            .Rotate Pt4, WorksheetFunction.PI() / 2
        End With
        
        Pt5(0) = pt3(0) - 1.73
        Pt5(1) = pt3(1) + 1.96
        Pt5(2) = 0


    Select Case (a Mod 3)
    Case 1 'BVC
    If Abs(Val(VA1(a + 1).KValue)) > 0 Then
            Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt3, AL_Dir("Blocks") & "BVC.dwg", 1, 1, 1, 0)
            anObj.Layer = "33"
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText("BVC", Pt5, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
        End With
    End If
    Case 2 'PVI
            Pt5(0) = pt3(0) - 3.77

            Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt3, AL_Dir("Blocks") & "PVI.dwg", 1, 1, 1, 0)
            anObj.Layer = "33"
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText("PVI(" + PVINO(a) + ")", Pt5, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
        End With
           'add PVI data
        Pt5(0) = pt3(0) - 1
        Pt5(1) = pt1(1) + 56.35
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(Pt5, AL_Dir("Blocks") & "VCdata.dwg", 1, 1, 1, 0)
        anObj.color = acGreen
        anObj.Layer = "33"
        
        attribs = anObj.GetAttributes
        Set attref = attribs(0)
        attref.TextString = "PVI(" + PVINO(a) + ")"
        Set attref = attribs(1)
        attref.TextString = "CH=" + Trim(Format(Val(VA1(a).Chainage), "0+000.000"))
        Set attref = attribs(2)
        attref.TextString = "EL=" + Format(Val(VA1(a).eli), "0.0000")
        Set attref = attribs(3)
        attref.TextString = "LVC=" + Format(Val(VA1(a).LVC), "0.0000")
        Set attref = attribs(4)
        attref.TextString = "R=" + Trim(Format(Val(VA1(a).KValue) * 100, "0"))
        Set attref = attribs(5)
        attref.TextString = "Mo=" + Trim(Format(Val(VA1(a).mo), "0.0000"))
        'add VCdata cloud
        Set anObj = ThisDrawing.ModelSpace.InsertBlock(Pt5, AL_Dir("Blocks") & "VCdata cloud.dwg", 1, 1, 1, 0)
        anObj.Layer = "60"
    Case 0 'EVC
    If Abs(Val(VA1(a - 1).KValue)) > 0 Then
            Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).InsertBlock(pt3, AL_Dir("Blocks") & "EVC.dwg", 1, 1, 1, 0)
            anObj.Layer = "33"
        Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddText("EVC", Pt5, 1.75)
        With anObj
            .color = acYellow
            .Layer = "33"
            .ScaleFactor = 0.75
        End With
    End If
    Case Else
    End Select
        anObj.Layer = "33"
    End If
Next


Set anObj = ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3)).AddPolyline(CLpt)
With anObj
    .color = acBlue
    .Layer = "30"
    .Linetype = "CONTINUOUS"
    .LinetypeGeneration = True
End With

For Each lineelement In ThisDrawing.Blocks("V" + Mid(ThisDrawing.name, 15, 3))
    Select Case lineelement.EntityName
    Case "AcDbLine"
        If lineelement.color = acGreen Then
            retPt = lineelement.StartPoint
            pt1(0) = retPt(0)
            pt1(1) = retPt(1)
            pt1(2) = retPt(2)
            retPt = lineelement.EndPoint
            pt2(0) = retPt(0)
            pt2(1) = retPt(1)
            pt2(2) = retPt(2)
            If Abs(pt1(0) - pt2(0)) < 0.0001 Then
                If Abs(CalElevation(pt1(0)) * 2.5 - pt1(1)) < 2 Then
                    pt1(1) = CalElevation(pt1(0)) * 2.5
                    lineelement.StartPoint = pt1
                End If
                If Abs(CalElevation(pt1(0)) * 2.5 - pt2(1)) < 2 Then
                    pt2(1) = CalElevation(pt1(0)) * 2.5
                    lineelement.EndPoint = pt2
                End If
            End If
        End If
    Case Else
    End Select
Next

'Cloud layer control
    Call test8
    
'Revision control
    Call DwgRevDescription
    
'File name control
 '   Call test7
End Sub

Private Sub CommandButton18_Click()
Me.Hide
For a = Val(TextBox1.Text) - 1 To ListBox1.ListCount - 1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)
    
    Call CommandButton17_Click
'    ThisDrawing.Close False
    
    ListBox1.Selected(a) = False
Open AL_ANSIPath(ProgramPath + "\ini\printdwg.ini") For Output As #1
    TextBox1.Text = a + 1
    Print #1, a + 2
    Print #1, ComboBox1.Text
Close #1
Next
Me.show

End Sub

Private Sub CommandButton19_Click()
Dim CLpt(0 To 902) As Double
    StartChainage = TextBox
For a = StartChainage To StartChainage + 300 Step 1
    Call CalXYA(a, CalHOffset(a), RetEast, RetNorth, RetAzimuth)
    CLpt((a - StartChainage) * 3 + 0) = RetEast
    CLpt((a - StartChainage) * 3 + 1) = RetNorth
    CLpt((a - StartChainage) * 3 + 2) = 0
Next
'draw new line
Set anObj = ThisDrawing.Blocks("H" + Mid(ThisDrawing.name, 15, 3)).AddPolyline(CLpt)
With anObj
    .color = acBlue
    .Layer = "29"
    .Linetype = "CENTER"
    .LinetypeScale = 0.015
    .LinetypeGeneration = True
End With

End Sub

Private Sub CommandButton2_Click()
ListBox1.RemoveItem ListBox1.ListIndex
End Sub

Private Sub CommandButton3_Click()
ListBox1.Clear
End Sub

Private Sub CommandButton8_Click()
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\dwglist.txt") For Input As #1
    Do
        Line Input #1, tempstr
        ListBox1.AddItem tempstr
    Loop Until EOF(1)
Close #1
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
'Horizontal alignment combo box
mypath = ProgramPath + "\AlignmentTools\DataTable\" ' Specify the path.
Myname = DirFirst(mypath + "*.ald") ' Find the first subdirectory.
Do While Myname <> ""   ' Run the loop.
    ' Skip the current and parent directories.
    If Myname <> "." And Myname <> ".." Then
        ' Use a bit comparison to make sure MyName is a directory.

        If Mid(Myname, 5, 1) = "H" Or Mid(Myname, 5, 1) = "h" Then
            ComboBox3.AddItem Myname  ' Display the directory name.
        End If
    End If
    Myname = DirNext()    ' Find the next directory.
Loop
    ComboBox3.ListIndex = 0
    
'HIP combo box
mypath = ProgramPath + "\AlignmentTools\DataTable\" ' Specify the path.
Myname = DirFirst(mypath + "*.ald") ' Find the first subdirectory.
Do While Myname <> ""   ' Run the loop.
    ' Skip the current and parent directories.
    If Myname <> "." And Myname <> ".." Then
        ' Use a bit comparison to make sure MyName is a directory.

        If UCase(Mid(Myname, 1, 3)) = "HIP" Then
            ComboBox1.AddItem Myname  ' Display the directory name.
        End If
    End If
    Myname = DirNext()    ' Find the next directory.
Loop
    ComboBox1.ListIndex = 0
    
'Vertical alignment combo box
mypath = ProgramPath + "\AlignmentTools\DataTable\" ' Specify the path.
Myname = DirFirst(mypath + "*.ald") ' Find the first subdirectory.
Do While Myname <> ""   ' Run the loop.
    ' Skip the current and parent directories.
    If Myname <> "." And Myname <> ".." Then
        ' Use a bit comparison to make sure MyName is a directory.

        If UCase(Mid(Myname, 5, 1)) = "V" Then
            ComboBox4.AddItem Myname  ' Display the directory name.
        End If
    End If
    Myname = DirNext()    ' Find the next directory.
Loop
    ComboBox4.ListIndex = 0
    
    
' SetUp INI
Dim fso
Set fso = CreateObject("Scripting.FileSystemObject")

   If fso.FileExists(ProgramPath + "\ini\ModifyMainlineDwg.ini") Then
        Open AL_ANSIPath(ProgramPath + "\ini\ModifyMainlineDwg.ini") For Input As #2
        Line Input #2, tempstr
        ComboBox1.Text = tempstr
        Line Input #2, tempstr
        ComboBox3.Text = tempstr
        Line Input #2, tempstr
        ComboBox4.Text = tempstr
        Line Input #2, tempstr
        TextBox1.Text = tempstr
        Close #2
   End If

'Load PVI number data
        a = 0
        Open AL_ANSIPath(mypath + "PVINO for T2JSV9.ALD") For Input As #2
        Do
            Line Input #2, tempstr
            PVINO(a) = tempstr
            a = a + 1
        Loop Until EOF(2)
        Close #2

End Sub

'loadAD
Sub loadAD()
    index = 0
    ListBox2.Clear
    Open AL_ANSIPath(mypath + ComboBox3.Value) For Random As #1 Len = Len(Ha(1))
    Do
        Get #1, , Ha(index)
        ListBox2.AddItem Ha(index).TSC + " " _
            + Format(Ha(index).Chainage, "0000.00000") + " " _
            + Format(Ha(index).length, "0000.00000") + " " _
            + Format(Ha(index).RadiusCurveType, "     0000.000") + " " _
            + Ha(index).CircularCurveNo
        index = index + 1
    Loop Until EOF(1)
    Close #1
    HAQuantity = index - 1
    ListBox2.ListIndex = 0
End Sub

'loadAD
Sub loadVAD()
    index = 0
    ListBox3.Clear
    Open AL_ANSIPath(mypath + ComboBox1.Value) For Random As #1 Len = Len(VA(1))
    Do
        Get #1, , VA(index)
        ListBox3.AddItem VA(index).Chainage
        index = index + 1
    Loop Until EOF(1)
    Close #1
    VAQuantity = index - 1
    ListBox3.ListIndex = 0
    

End Sub

'loadAD
Sub loadVA1D()
    index = 0
    ListBox4.Clear
    Open AL_ANSIPath(mypath + ComboBox4.Value) For Random As #1 Len = Len(VA1(1))
    Do
        Get #1, , VA1(index)
        ListBox4.AddItem VA1(index).Chainage
        index = index + 1
    Loop Until EOF(1)
    Close #1
    VA1Quantity = index - 1
    ListBox4.ListIndex = 0
    

End Sub


Private Sub UserForm_Terminate()
Open AL_ANSIPath(ProgramPath + "\ini\ModifyMainlineDwg.ini") For Output As #1
Print #1, ComboBox1.Text
Print #1, ComboBox3.Text
Print #1, ComboBox4.Text
Print #1, TextBox1.Text
Close #1
End Sub

Sub CalXYA(ch, woffset, East, North, Azimuth)
            For a = 1 To HAQuantity - 1
                If Val(Ha(a).Chainage) > Val(ch) Then
                    CurrentIndex = a - 1
                    Exit For
                Else
                    If Val(Ha(a).Chainage) = Val(ch) Then
                    CurrentIndex = a
                    End If
                End If
            Next
'    MsgBox HA(CurrentIndex).CircularCurveNo
    Select Case Ha(CurrentIndex).TSC
    Case "TT", "CT", "ST"
        astaa = Val(Ha(CurrentIndex).Chainage)
        pstaa = ch
        xx = Val(Ha(CurrentIndex).NE.Easting)
        yy = Val(Ha(CurrentIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            WW = woffset
        If pstaa = astaa Then
        If WW = 0 Then
            East = xx
            North = yy
            Azimuth = amzz
        Else
            East = tx(xx, yy, amzz + 90, 0, WW, 0)
            North = ty(xx, yy, amzz + 90, 0, WW, 0)
            Azimuth = amzz
        End If
        Else
            East = _
                tx(xx, yy, amzz, astaa, pstaa, WW)
            North = _
                ty(xx, yy, amzz, astaa, pstaa, WW)
            Azimuth = amzz
        End If
    Case "TS", "SS"
        astaa = Val(Ha(CurrentIndex).Chainage)
        pstaa = ch
        xx = Val(Ha(CurrentIndex).NE.Easting)
        yy = Val(Ha(CurrentIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            WW = woffset
        If pstaa = astaa Then
        If WW = 0 Then
            East = xx
            North = yy
            Azimuth = amzz
        Else
            East = tx(xx, yy, amzz + 90, 0, WW, 0)
            North = ty(xx, yy, amzz + 90, 0, WW, 0)
            Azimuth = amzz
        End If
        Else
            RR = Val(Ha(CurrentIndex + 1).RadiusCurveType)
            judg = Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(Ha(CurrentIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex).Azimuth, 8, 6) / 3600)
            If judg < 0 And Abs(judg) < 180 Then
                RR = -RR
            End If
            lss = Val(Ha(CurrentIndex).length)
            East = _
                sx(xx, yy, astaa, pstaa, RR, lss, WW, amzz, Ha(CurrentIndex).RadiusCurveType)
            North = _
                sy(xx, yy, astaa, pstaa, RR, lss, WW, amzz, Ha(CurrentIndex).RadiusCurveType)
            Azimuth = sa(astaa, pstaa, RR, lss, amzz, Ha(CurrentIndex).RadiusCurveType)
        End If
    Case "SC", "CC", "TC"
        astaa = Val(Ha(CurrentIndex).Chainage)
        pstaa = ch
        xx = Val(Ha(CurrentIndex).NE.Easting)
        yy = Val(Ha(CurrentIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            WW = woffset
        If pstaa = astaa Then
        If WW = 0 Then
            East = xx
            North = yy
            Azimuth = amzz
        Else
            East = tx(xx, yy, amzz + 90, 0, WW, 0)
            North = ty(xx, yy, amzz + 90, 0, WW, 0)
            Azimuth = amzz
        End If
        Else
            RR = Val(Ha(CurrentIndex).RadiusCurveType)
            judg = Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(Ha(CurrentIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex).Azimuth, 8, 6) / 3600)
            If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
                RR = -RR
            End If
            East = _
                CX(xx, yy, astaa, amzz, RR, pstaa, WW)
            North = _
                CY(xx, yy, astaa, amzz, RR, pstaa, WW)
            Azimuth = CA(xx, yy, astaa, amzz, RR, pstaa, WW)
        End If
    Case "CS"
        If Ha(CurrentIndex + 1).TSC = "SC" Then
            astaa = Val(Ha(CurrentIndex).Chainage)
            pstaa = ch
            xx = Val(Ha(CurrentIndex).NE.Easting)
            yy = Val(Ha(CurrentIndex).NE.Northing)
                DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
                MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
                ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
                alfaa1 = cdms(DD, MM, ss)
                WW = woffset
            If pstaa = astaa Then
        If WW = 0 Then
            East = xx
            North = yy
            Azimuth = amzz - 180
        Else
            East = tx(xx, yy, alfaa1 + 90, 0, WW, 0)
            North = ty(xx, yy, alfaa1 + 90, 0, WW, 0)
            Azimuth = amzz - 180
        End If
            Else
                RR1 = Val(Ha(CurrentIndex - 1).RadiusCurveType)
                RR2 = Val(Ha(CurrentIndex + 1).RadiusCurveType)
                judg = Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(Ha(CurrentIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex).Azimuth, 8, 6) / 3600)
                If judg < 0 And Abs(judg) < 180 Then
                    RR1 = -RR1
                    RR2 = -RR2
                End If
                lee = Val(Ha(CurrentIndex).length)
                East = _
                    EX(xx, yy, astaa, alfaa1, lee, RR1, RR2, pstaa, WW, Trim(Ha(CurrentIndex).RadiusCurveType))
                North = _
                    EY(xx, yy, astaa, alfaa1, lee, RR1, RR2, pstaa, WW, Trim(Ha(CurrentIndex).RadiusCurveType))
                Azimuth = Ea(astaa, alfaa1, lee, RR1, RR2, pstaa, Trim(Ha(CurrentIndex).RadiusCurveType))
            End If
        Else
            astaa = 0
            pstaa = Val(Ha(CurrentIndex + 1).Chainage) - ch
            xx = Val(Ha(CurrentIndex + 1).NE.Easting)
            yy = Val(Ha(CurrentIndex + 1).NE.Northing)
                DD = Val(Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3)) + 180
                MM = Val(Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2))
                ss = Val(Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6))
                amzz = cdms(DD, MM, ss)
                WW = -woffset
           If pstaa = 0 Then
        If WW = 0 Then
            East = xx
            North = yy
             Azimuth = amzz - 180
       Else
            East = tx(xx, yy, amzz + 90, 0, WW, 0)
            North = ty(xx, yy, amzz + 90, 0, WW, 0)
              Azimuth = amzz - 180
       End If
            Else
                RR = Val(Ha(CurrentIndex - 1).RadiusCurveType)
                judg = Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(Ha(CurrentIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex).Azimuth, 8, 6) / 3600)
                If judg > 0 And Abs(judg) < 180 Then
                    RR = -RR
                End If
                lss = Val(Ha(CurrentIndex).length)
                East = _
                    sx(xx, yy, astaa, pstaa, RR, lss, WW, amzz, Ha(CurrentIndex).RadiusCurveType)
                North = _
                    sy(xx, yy, astaa, pstaa, RR, lss, WW, amzz, Ha(CurrentIndex).RadiusCurveType)
              Azimuth = sa(astaa, pstaa, RR, lss, amzz, Ha(CurrentIndex).RadiusCurveType) - 180
            End If
        End If
    Case Else
    End Select
End Sub

Function CalHOffset(ch)
        For a = 0 To VAQuantity - 1
            If Val(VA(a).Chainage) > ch Then
                CurrentIndex = a - 1
                Exit For
            ElseIf Val(VA(a).Chainage) = ch Then
                CurrentIndex = a
            End If
        Next
    
    If IsNumeric(VA(CurrentIndex).eli) Then
            'SYVL(ASTA, S1, S2, ELI, LVC, PSTA)
            CalHOffset = SYVL(Val(VA(CurrentIndex - 1).Chainage), _
                        Val(VA(CurrentIndex - 1).Grade), _
                        Val(VA(CurrentIndex + 1).Grade), _
                        Val(VA(CurrentIndex).eli), _
                        Val(VA(CurrentIndex).LVC), _
                        ch _
                        )
    Else
        If IsNumeric(VA(CurrentIndex + 1).eli) Then
            'syvl
            CalHOffset = SYVL(Val(VA(CurrentIndex).Chainage), _
                        Val(VA(CurrentIndex).Grade), _
                        Val(VA(CurrentIndex + 2).Grade), _
                        Val(VA(CurrentIndex + 1).eli), _
                        Val(VA(CurrentIndex + 1).LVC), _
                        ch _
                        )
        Else
            'TVL(ASTA, S, ELI, PSTA)
            CalHOffset = TVL(Val(VA(CurrentIndex).Chainage), _
                        Val(VA(CurrentIndex).Grade), _
                        Val(VA(CurrentIndex).Elevation), _
                        ch _
                        )
        End If
    End If
End Function

Function CalElevation(ch)
        For a = 0 To VA1Quantity - 1
            If Val(VA1(a).Chainage) > ch Then
                CurrentIndex = a - 1
                Exit For
            ElseIf Val(VA1(a).Chainage) = ch Then
                CurrentIndex = a
            End If
        Next
    
    If IsNumeric(VA1(CurrentIndex).eli) Then
            'SYVL(ASTA, S1, S2, ELI, LVC, PSTA)
            CalElevation = SYVL(Val(VA1(CurrentIndex - 1).Chainage), _
                        Val(VA1(CurrentIndex - 1).Grade), _
                        Val(VA1(CurrentIndex + 1).Grade), _
                        Val(VA1(CurrentIndex).eli), _
                        Val(VA1(CurrentIndex).LVC), _
                        ch _
                        )
    Else
        If IsNumeric(VA1(CurrentIndex + 1).eli) Then
            'syvl
            CalElevation = SYVL(Val(VA1(CurrentIndex).Chainage), _
                        Val(VA1(CurrentIndex).Grade), _
                        Val(VA1(CurrentIndex + 2).Grade), _
                        Val(VA1(CurrentIndex + 1).eli), _
                        Val(VA1(CurrentIndex + 1).LVC), _
                        ch _
                        )
        Else
            'TVL(ASTA, S, ELI, PSTA)
            CalElevation = TVL(Val(VA1(CurrentIndex).Chainage), _
                        Val(VA1(CurrentIndex).Grade), _
                        Val(VA1(CurrentIndex).Elevation), _
                        ch _
                        )
        End If
    End If
End Function

Function Calgradient(ch)
' This fuction is revised for drawing modification, VC grade is not support, only calculate all slope grade
        For a = 0 To VA1Quantity - 1
            If Val(VA1(a).Chainage) > ch Then
                CurrentIndex = a - 1
                Exit For
            ElseIf Val(VA1(a).Chainage) = ch Then
                CurrentIndex = a
            End If
        Next
    If IsNumeric(VA1(CurrentIndex).eli) Then
            'SYVL(ASTA, S1, S2, ELI, LVC, PSTA)
            Calgradient = TVg(VA1(CurrentIndex + 1).Grade)
    Else
        If IsNumeric(VA1(CurrentIndex + 1).eli) Then
            'syvl
            Calgradient = TVg(VA1(CurrentIndex).Grade)
        Else
            'TVL(ASTA, S, ELI, PSTA)
            Calgradient = TVg(VA1(CurrentIndex).Grade)
        End If
    End If
End Function
