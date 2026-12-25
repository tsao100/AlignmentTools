Dim Ha(0 To 500) As AlignmentData
Dim VA(700) As VerticalAlignment
Dim HAQuantity As Integer       'Number of horizontal alignment records
Dim VAQuantity As Integer       'Number of horizontal alignment records
Dim pt1(0 To 2) As Double
Dim pt2(0 To 2) As Double
Dim pt3(0 To 2) As Double
Dim Pt4(0 To 2) As Double
Dim Pt5(0 To 2) As Double

Dim InsertPoint(0 To 2) As Double
Dim DrawXScale As Double
Dim DrawYAmplitude As Double


Private Sub CommandButton1_Click()
    Dim sFilter As String
    'set the filter: show text files and all the files
    sFilter = AL_T("txt.horizontalAlignmentFilesHAld")
    'let the user select a file, ensuring that it exists
    TextBox1.Text = ShowOpenFileDialog(AL_T("txt.selectTheFileToOpen"), sFilter, "ald", _
  "", OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST Or OFN_EXPLORER)
End Sub

Private Sub CommandButton2_Click()
    Dim sFilter As String
    'set the filter: show text files and all the files
    sFilter = AL_T("txt.verticalAlignmentFilesVAld")
    'let the user select a file, ensuring that it exists
    TextBox2.Text = ShowOpenFileDialog(AL_T("txt.selectTheFileToOpen"), sFilter, "ald", _
  "", OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST Or OFN_EXPLORER)

End Sub

Private Sub DrawPlan()
ReDim CLpt(0 To Val(TextBox4.Value) * 3 + 2) As Double
    StartChainage = Val(TextBox3.Value)
For a = StartChainage To StartChainage + Val(TextBox4.Value) Step 1
    Call CalXYA(a, 0, RetEast, RetNorth, RetAzimuth)
    CLpt((a - StartChainage) * 3 + 0) = RetEast
    CLpt((a - StartChainage) * 3 + 1) = RetNorth
    CLpt((a - StartChainage) * 3 + 2) = 0
Next

'add layers and lineType
ThisDrawing.Layers.Add "29"
ThisDrawing.Layers.Add "30"
ThisDrawing.Layers.Add "18"
ThisDrawing.Layers.Add "33"
ThisDrawing.Layers.Add "1"

ThisDrawing.Linetypes.Load "CENTER", "acad.lin"


'draw new line
Set anObj = ThisDrawing.ModelSpace.AddPolyline(CLpt)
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

Call CalXYA(Val(TextBox3.Value), 0, pt1(0), pt1(1), RetAzimuth)
    insertangle = WorksheetFunction.Radians(-RetAzimuth)
    Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, AL_Dir("Blocks") & "MatchLine1.dwg", 1, 1, 1, insertangle)
    attribs = anObj.GetAttributes
    Set attref = attribs(0)
    attref.TextString = "MATCH LINE " + Trim(Format(Val(TextBox3.Value), "0+000"))

Call CalXYA(Val(TextBox3.Value) + Val(TextBox4.Value), 0, pt1(0), pt1(1), RetAzimuth)
    insertangle = WorksheetFunction.Radians(-RetAzimuth)
    Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, AL_Dir("Blocks") & "MatchLine2.dwg", 1, 1, 1, insertangle)
    attribs = anObj.GetAttributes
    Set attref = attribs(0)
    attref.TextString = "MATCH LINE " + Trim(Format(Val(TextBox3.Value) + Val(TextBox4.Value), "0+000"))

   
    Dim ucsobj As AcadUCS
    Dim origin(0 To 2) As Double
    Dim xAxisPnt(0 To 2) As Double
    Dim yAxisPnt(0 To 2) As Double
    
    ' Define the UCS
    origin(2) = 0#
    xAxisPnt(2) = 0#
    yAxisPnt(2) = 0#
    
    Call CalXYA(Val(TextBox3.Value) + Val(TextBox4.Value) / 2, 0, origin(0), origin(1), RetAzimuth)
    Call CalXYA(Val(TextBox3.Value) + Val(TextBox4.Value) / 2 + 1, 0, xAxisPnt(0), xAxisPnt(1), RetAzimuth)
    Call CalXYA(Val(TextBox3.Value) + Val(TextBox4.Value) / 2, -10, yAxisPnt(0), yAxisPnt(1), RetAzimuth)

    ' Add the UCS to the UserCoordinatesSystems collection
    ThisDrawing.SendCommand ("ucs" + vbCr)
    ThisDrawing.SendCommand ("n" + vbCr)
    ThisDrawing.SendCommand ("3")
    ThisDrawing.SendCommand (str(origin(0)) + "," + Trim(str(origin(1))))
    ThisDrawing.SendCommand (str(xAxisPnt(0)) + "," + Trim(str(xAxisPnt(1))))
    ThisDrawing.SendCommand (str(yAxisPnt(0)) + "," + Trim(str(yAxisPnt(1))) + vbCr)
    
    ThisDrawing.SendCommand ("ucs" + vbCr)
    ThisDrawing.SendCommand ("s" + vbCr)
    ThisDrawing.SendCommand ("PlanUCS" + vbCr)

' Create profile View
    'Add a viewport, turn it on, and make it a floating viewport
    'X = 0.0576     Y = 0.3917
    Dim newPViewport As AcadPViewport
    Dim cpoint(0 To 2) As Double 'button left corner of view
    ViewWidth = 0.648
    ViewHeight = 0.18
    
    cpoint(0) = 0.0576 + ViewWidth / 2
    cpoint(1) = 0.3917 + ViewHeight / 2
    cpoint(2) = 0
    Set newPViewport = ThisDrawing.PaperSpace.AddPViewport(cpoint, ViewWidth, ViewHeight)
    ThisDrawing.ActiveSpace = acPaperSpace
    
    ZoomAll

    newPViewport.ViewportOn = True
        newPViewport.Display True
    
    ThisDrawing.MSpace = True
    ThisDrawing.ActivePViewport = newPViewport
    
    ThisDrawing.SendCommand ("ucs" + vbCr)
    ThisDrawing.SendCommand ("r" + vbCr)
    ThisDrawing.SendCommand ("PlanUCS" + vbCr)
    
    ThisDrawing.SendCommand ("Plan" + vbCr + vbCr)
    

    ZoomCenter origin, 90
    'save this paln view
    ThisDrawing.SendCommand ("-view" + vbCr)
    ThisDrawing.SendCommand ("s" + vbCr)
    ThisDrawing.SendCommand ("PlanView" + vbCr)
    
    ThisDrawing.MSpace = False

End Sub
Private Sub addTitleBlock()
    ' Title Block
    pt1(0) = 0
    pt1(1) = 0
    pt1(2) = 0
    Set anObj = ThisDrawing.PaperSpace.InsertBlock(pt1, AL_Dir("Templates") & "FRAME_SYC_A1_A1.dwg", 1, 1, 1, 0)
    anObj.Layer = "1"
End Sub

Private Sub DrawProfile()

ReDim CLpt(0 To Val(TextBox4.Value) * 3 + 2) As Double
    StartChainage = Val(TextBox3.Value)
For a = StartChainage To StartChainage + Val(TextBox4.Value) Step 1
    CLpt((a - StartChainage) * 3 + 0) = a
    CLpt((a - StartChainage) * 3 + 1) = CalElevation(a) * Val(TextBox6.Value)
    CLpt((a - StartChainage) * 3 + 2) = 0
Next

Set anObj = ThisDrawing.ModelSpace.AddPolyline(CLpt)
With anObj
    .color = acBlue
    .Layer = "30"
    .Linetype = "CONTINUOUS"
    .LinetypeGeneration = True
End With

'Add Vertical curve data
For a = 0 To VAQuantity - 1
    If Val(VA(a).Chainage) >= StartChainage And Val(VA(a).Chainage) <= StartChainage + 300 Then
        pt2(0) = Val(VA(a).Chainage)
        pt2(1) = -2.25
        pt2(2) = 0
        pt3(0) = pt2(0)
        pt3(1) = Val(VA(a).Elevation) * 2.5
        pt3(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddLine(pt2, pt3)
        With anObj
            .color = acGreen
            .Layer = "33"
        End With
        
        pt1(1) = 0.1462
        pt1(2) = 0
        pt1(0) = (Val(VA(a).Chainage) - StartChainage) / 500 + 0.0816
        
        Set anObj = ThisDrawing.PaperSpace.InsertBlock(pt1, "ChEl", 1, 1, 1, 0)
        attribs = anObj.GetAttributes
        Set attref = attribs(0)
        attref.TextString = Format(Val(VA(a).Chainage), "0+000.000")
        Set attref = attribs(1)
        attref.TextString = Format(CalElevation(Val(VA(a).Chainage)), "0.000")
       
        
        
        Pt5(0) = pt3(0) - 1.73
        Pt5(1) = pt3(1) + 1.96
        Pt5(2) = 0


    Select Case (a Mod 3)
    Case 0 'BVC
        If Abs(Val(VA(a + 1).KValue)) > 0 Then
                Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt3, AL_Dir("Blocks") & "BVC.dwg", 1, 1, 1, 0)
                anObj.Layer = "33"
            Set anObj = ThisDrawing.ModelSpace.AddText("BVC", Pt5, 1.75)
            With anObj
                .color = acYellow
                .Layer = "33"
                .ScaleFactor = 0.75
            End With
        End If
    Case 1 'PVI
            Pt5(0) = pt3(0) - 3.77

            Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt3, AL_Dir("Blocks") & "PVI.dwg", 1, 1, 1, 0)
            anObj.Layer = "33"
'        Set anObj = ThisDrawing.ModelSpace.AddText("PVI(" + PVINO(a) + ")", pt5, 1.75)
'        With anObj
'            .Color = acYellow
'            .Layer = "33"
'            .ScaleFactor = 0.75
'        End With
           'add PVI data
        Pt5(0) = pt3(0) - 1
        Pt5(1) = pt1(1) + 56.35
        Set anObj = ThisDrawing.ModelSpace.InsertBlock(Pt5, AL_Dir("Blocks") & "VCdata.dwg", 1, 1, 1, 0)
        anObj.color = acGreen
        anObj.Layer = "33"
        
        attribs = anObj.GetAttributes
'        Set attref = attribs(0)
'        attref.TextString = "PVI(" + PVINO(a) + ")"
        Set attref = attribs(1)
        attref.TextString = "CH=" + Trim(Format(Val(VA(a).Chainage), "0+000.000"))
        Set attref = attribs(2)
        attref.TextString = "EL=" + Format(Val(VA(a).eli), "0.0000")
        Set attref = attribs(3)
        attref.TextString = "LVC=" + Format(Val(VA(a).LVC), "0.0000")
        Set attref = attribs(4)
        attref.TextString = "R=" + Trim(Format(Val(VA(a).KValue) * 100, "0"))
        Set attref = attribs(5)
        attref.TextString = "Mo=" + Trim(Format(Val(VA(a).mo), "0.0000"))
    Case 2 'EVC
        If Abs(Val(VA(a - 1).KValue)) > 0 Then
                Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt3, AL_Dir("Blocks") & "EVC.dwg", 1, 1, 1, 0)
                anObj.Layer = "33"
            Set anObj = ThisDrawing.ModelSpace.AddText("EVC", Pt5, 1.75)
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


' Create profile View
    'Add a viewport, turn it on, and make it a floating viewport
    'X = 0.0816     Y = 0.2127
    Dim newPViewport As AcadPViewport
    Dim cpoint(0 To 2) As Double 'button left corner of view

    ViewWidth = 0.6
    ViewHeight = 0.15
    
    cpoint(0) = 0.0816 + ViewWidth / 2
    cpoint(1) = 0.2127 + ViewHeight / 2
    cpoint(2) = 0
    Set newPViewport = ThisDrawing.PaperSpace.AddPViewport(cpoint, ViewWidth, ViewHeight)
    ThisDrawing.ActiveSpace = acPaperSpace
    
    ZoomAll

    newPViewport.ViewportOn = True
        newPViewport.Display True
    
    ThisDrawing.MSpace = True
    ThisDrawing.ActivePViewport = newPViewport
    
    viewObjWidth = 300
    viewObjheight = 75
    cpoint(0) = Val(TextBox3.Value) + Val(TextBox4.Value) / 2
    cpoint(1) = (CLpt(1) + CLpt(Val(TextBox4.Value) * 3 + 1)) / 2
    cpoint(1) = Int(cpoint(1) / 12.5) * 12.5 + 12.5
    cpoint(2) = 0
     
    ZoomCenter cpoint, 75
    'save this profile view.
    ThisDrawing.SendCommand ("-view" + vbCr)
    ThisDrawing.SendCommand ("s" + vbCr)
    ThisDrawing.SendCommand ("ProfileView" + vbCr)
    
    ThisDrawing.MSpace = False
    
    pt1(0) = 0.0816
    pt1(1) = 0.2127
    pt1(2) = 0

    Set anObj = ThisDrawing.PaperSpace.InsertBlock(pt1, AL_Dir("Blocks") & "ELaxis.dwg", 1, 1, 1, 0)
    anObj.Layer = "1"

        attribs = anObj.GetAttributes
        For a = 0 To 5
            Set attref = attribs(a)
            attref.TextString = Trim(Format(cpoint(1) / 2.5 + a * 5 - 15, "0"))
            Set attref = attribs(5 - a + 6)
            attref.TextString = Trim(Format(cpoint(1) / 2.5 + a * 5 - 15, "0"))
        Next
    
    pt1(1) = 0.1462
    pt1(2) = 0
    For a = StartChainage To StartChainage + Val(TextBox4.Value) Step 10
    
        pt2(0) = a
        pt2(1) = -2.25
        pt2(2) = 0
        pt3(0) = pt2(0)
        pt3(1) = CalElevation(a) * 2.5
        pt3(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddLine(pt2, pt3)
        With anObj
            .color = acGreen
            .Layer = "33"
        End With
        
        pt1(0) = (a - StartChainage) / 500 + 0.0816
                Set anObj = ThisDrawing.PaperSpace.InsertBlock(pt1, "ChEl", 1, 1, 1, 0)
                attribs = anObj.GetAttributes
                Set attref = attribs(0)
                attref.TextString = Format(a, "0+000.000")
                Set attref = attribs(1)
                attref.TextString = Format(CalElevation(a), "0.000")
    Next
    
    
    
End Sub

Private Sub MakeBlockDefinition()
    ' Create Definition of Chainage Elevation Block
    Dim StPoint(0 To 2) As Double
    Dim EndPoint(0 To 2) As Double
    StPoint(0) = 0
    StPoint(1) = 0
    StPoint(2) = 0
    EndPoint(0) = 0
    EndPoint(1) = 0.0665
    EndPoint(2) = 0
    
    ThisDrawing.Layers.Add "34"
    
    ThisDrawing.Blocks.Add StPoint, "ChEl"
    
    Set anObj = ThisDrawing.Blocks("ChEl").AddLine(StPoint, EndPoint)
    anObj.color = acGreen
    anObj.Layer = "34"

    StPoint(2) = 0
    StPoint(0) = -0.002
    
    StPoint(1) = 0.001
    Set anObj = ThisDrawing.Blocks("ChEl").AddAttribute(0.0035, acAttributeModeNormal, "Chainage", StPoint, "Chainage", "170+400.000")
    anObj.Rotation = WorksheetFunction.PI() / 2
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75
    anObj.Layer = "34"
    
    StPoint(1) = 0.049
    Set anObj = ThisDrawing.Blocks("ChEl").AddAttribute(0.0035, acAttributeModeNormal, "Elevation", StPoint, "Elevation", "123.123")
    anObj.Rotation = WorksheetFunction.PI() / 2
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75
    anObj.Layer = "34"
    
    
End Sub

Private Sub CommandButton3_Click()
    Call Initialize
    Call MakeBlockDefinition
    Call addTitleBlock
    Call DrawPlan
    Call DrawProfile
End Sub

Private Sub Initialize()
    AutoCAD.Documents.Add AL_Dir("Templates") & "acadiso.dwt"
    Call loadAD
    Call loadVAD
End Sub


Private Sub CommandButton4_Click()
    Call Initialize
    ThisDrawing.TextStyles("Standard").BigFontFile = "dayump.shx"
    ThisDrawing.TextStyles("Standard").fontFile = "thromans.shx"
    Call CreatePlanScheme
    Call MakeBlocks1   'Make bloacks for gradient and vertica curve data text
    Call CreateProfileScheme
'    Call DrawAlignmentData
End Sub
Private Sub MakeBlocks1()
' Blocks for Gradient text
    Dim StPoint(0 To 2) As Double
    
    ThisDrawing.Blocks.Add InsertPoint, "GradientData"
    StPoint(2) = 0
    StPoint(0) = 0
    
    StPoint(1) = 0
    Set anObj = ThisDrawing.Blocks("GradientData").AddAttribute(1.25, acAttributeModeNormal, "Chainage", StPoint, "Chainage", "170+400.0000")
    anObj.color = acYellow
    anObj.HorizontalAlignment = acHorizontalAlignmentCenter
    anObj.ScaleFactor = 0.75
    
    ThisDrawing.Blocks.Add InsertPoint, "CurveData"
    StPoint(2) = 0
    StPoint(0) = 0
    
    StPoint(1) = 0
    Set anObj = ThisDrawing.Blocks("CurveData").AddAttribute(1.25, acAttributeModeNormal, "Radius", StPoint, "Radius", "R=+4000")
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75
    
     StPoint(1) = 150
    Set anObj = ThisDrawing.Blocks("CurveData").AddAttribute(1.25, acAttributeModeNormal, "Elevation", StPoint, "Elevation", "EL=40.0000")
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75
  
     StPoint(1) = 300
    Set anObj = ThisDrawing.Blocks("CurveData").AddAttribute(1.25, acAttributeModeNormal, "Chainage", StPoint, "Chainage", "275+000.000")
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75
    
     StPoint(1) = 450
    Set anObj = ThisDrawing.Blocks("CurveData").AddAttribute(1.25, acAttributeModeNormal, "PVI", StPoint, "PVI", "PVI")
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75


End Sub



Private Sub DrawAlignmentData()
    ThisDrawing.Blocks.Add InsertPoint, "PointData"
    Dim StPoint(0 To 2) As Double
    StPoint(2) = 0
    StPoint(0) = -52
    
    StPoint(1) = 0
    Set anObj = ThisDrawing.Blocks("PointData").AddAttribute(1.25, acAttributeModeNormal, "Chainage", StPoint, "Chainage", "170+400.0000")
    anObj.Rotation = WorksheetFunction.PI() / 2
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75
    
    StPoint(1) = 1082
    Set anObj = ThisDrawing.Blocks("PointData").AddAttribute(1.25, acAttributeModeNormal, "Easting", StPoint, "Easting", "123456.12345")
    anObj.Rotation = WorksheetFunction.PI() / 2
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75
    
    StPoint(1) = 2275
    Set anObj = ThisDrawing.Blocks("PointData").AddAttribute(1.25, acAttributeModeNormal, "Northing", StPoint, "Northing", "1234567.12345")
    anObj.Rotation = WorksheetFunction.PI() / 2
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75
    
    StPoint(1) = 3560
    Set anObj = ThisDrawing.Blocks("PointData").AddAttribute(1.25, acAttributeModeNormal, "Elevation", StPoint, "Elevation", "123.1234")
    anObj.Rotation = WorksheetFunction.PI() / 2
    anObj.color = acYellow
    anObj.ScaleFactor = 0.75
        InsertPoint(1) = InsertPoint(1) - 3 * DrawYAmplitude
    
'Horzontol control point
    For a = 0 To HAQuantity - 1
        If Val(Ha(a).Chainage) > Val(VA(0).Chainage) And Val(Ha(a).Chainage) < Val(VA(VAQuantity - 1).Chainage) Then
            Call CalXYA(Val(Ha(a).Chainage), 0, RetEasting, RetNorthing, RetAzimuth)

            pt1(0) = InsertPoint(0) + Val(Ha(a).Chainage)
            pt1(1) = InsertPoint(1)
            pt1(2) = 0
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, "PointData", 1, 1, 1, 0)
            attribs = anObj.GetAttributes
            Set attref = attribs(0)
            attref.TextString = Format(Val(Ha(a).Chainage), "0+000.0000")
            Set attref = attribs(1)
            attref.TextString = Format(RetEasting, "0.00000")
            Set attref = attribs(2)
            attref.TextString = Format(RetNorthing, "0.00000")
            Set attref = attribs(3)
            attref.TextString = Format(CalElevation(Val(Ha(a).Chainage)), "0.0000")
        End If
    Next
'Vertical control point
    For a = 0 To VAQuantity - 1
        If Val(VA(a).Chainage) > Val(Ha(0).Chainage) And Val(VA(a).Chainage) < Val(Ha(HAQuantity - 1).Chainage) Then
            Call CalXYA(Val(VA(a).Chainage), 0, RetEasting, RetNorthing, RetAzimuth)

            pt1(0) = InsertPoint(0) + Val(VA(a).Chainage)
            pt1(1) = InsertPoint(1)
            pt1(2) = 0
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, "PointData", 1, 1, 1, 0)
            attribs = anObj.GetAttributes
            Set attref = attribs(0)
            attref.TextString = Format(Val(VA(a).Chainage), "0+000.0000")
            Set attref = attribs(1)
            attref.TextString = Format(RetEasting, "0.00000")
            Set attref = attribs(2)
            attref.TextString = Format(RetNorthing, "0.00000")
            Set attref = attribs(3)
            attref.TextString = Format(CalElevation(Val(VA(a).Chainage)), "0.0000")
        End If
    Next
    
    'Per 100M
    For a = Int(Val(Ha(0).Chainage) / 100) * 100 To Val(Ha(HAQuantity - 1).Chainage) Step 100
        If a >= Val(VA(0).Chainage) And a <= Val(VA(VAQuantity - 1).Chainage) Then
            Call CalXYA(a, 0, RetEasting, RetNorthing, RetAzimuth)
            
            pt1(0) = InsertPoint(0) + a
            pt1(1) = InsertPoint(1)
            pt1(2) = 0
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, "PointData", DrawYAmplitude / 1000, DrawYAmplitude / 1000, DrawYAmplitude / 1000, 0)
            attribs = anObj.GetAttributes
            Set attref = attribs(0)
            attref.TextString = Format(a, "0+000.0000")
            Set attref = attribs(1)
            attref.TextString = ""
            Set attref = attribs(2)
            attref.TextString = ""
            Set attref = attribs(3)
            attref.TextString = ""
        End If
    Next

End Sub
Private Sub CreatePlanScheme()
    Dim StPoint(0 To 2) As Double
    Dim EndPoint(0 To 2) As Double
    Dim MidPoint(0 To 2) As Double
    Dim MidPoint1(0 To 2) As Double
    
    InsertPoint(0) = 0
    InsertPoint(1) = 0
    InsertPoint(2) = 0
    DrawXScale = 1
    DrawYAmplitude = 4
    
    For CurrentIndex = 0 To HAQuantity - 2
    Select Case Ha(CurrentIndex).TSC
    Case "TT", "CT", "ST" 'Draw a line
        StPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex).Chainage) / DrawXScale
        StPoint(1) = InsertPoint(1) + DrawYAmplitude
        StPoint(2) = 0
        EndPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex + 1).Chainage) / DrawXScale
        EndPoint(1) = InsertPoint(1) + DrawYAmplitude
        EndPoint(2) = 0
        MidPoint(0) = (StPoint(0) + EndPoint(0)) / 2
        MidPoint(1) = StPoint(1) + 1
        MidPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
        anObj.color = acRed
        Set anObj = ThisDrawing.ModelSpace.AddText("L=" & Format(Trim(Ha(CurrentIndex).length), "0.000"), MidPoint, 1.25) '<<<<<<Add text
        anObj.color = acYellow
        anObj.HorizontalAlignment = 1
        anObj.Move InsertPoint, MidPoint
    Case "TS", "SS"    'Draw a spiral
        StPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex).Chainage) / DrawXScale
        StPoint(1) = InsertPoint(1) + DrawYAmplitude
        StPoint(2) = 0
        EndPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex + 1).Chainage) / DrawXScale
        EndPoint(2) = 0
        MidPoint(0) = (StPoint(0) + EndPoint(0)) / 2
        MidPoint(2) = 0
        MidPoint1(0) = (StPoint(0) + EndPoint(0)) / 2
        MidPoint1(2) = 0
            DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            If Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6) / 3600 < Mid(Ha(CurrentIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex).Azimuth, 8, 6) / 3600 Then
                EndPoint(1) = InsertPoint(1) + DrawYAmplitude * 2 - 2
                MidPoint(1) = (EndPoint(1) - StPoint(1)) / 2 + StPoint(1) + 1
                MidPoint1(1) = MidPoint(1) - 3
            Else
                EndPoint(1) = InsertPoint(1) + 2
                MidPoint(1) = (EndPoint(1) - StPoint(1)) / 2 + StPoint(1) + 1
                MidPoint1(1) = MidPoint(1) - 3
            End If

            
            WW = 0
        Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
        anObj.color = acGreen 'Spiral uses color 3
        Set anObj = ThisDrawing.ModelSpace.AddText("L=" & Format(Trim(Ha(CurrentIndex).length), "0.000"), MidPoint, 1.25) '<<<<<<Add L text
        anObj.color = acYellow
        anObj.HorizontalAlignment = 1
        anObj.Move InsertPoint, MidPoint
        anObj.Rotation = WorksheetFunction.Radians(rtopa(EndPoint(0) - StPoint(0), EndPoint(1) - StPoint(1)))
        Set anObj = ThisDrawing.ModelSpace.AddText("RL=" & Format(Trim(Ha(CurrentIndex + 1).RadiusCurveType * Ha(CurrentIndex).length), "0.000"), MidPoint, 1.25) '<<<<<<Add R text
        anObj.color = acYellow
        anObj.HorizontalAlignment = 1
        anObj.Move InsertPoint, MidPoint1
        anObj.Rotation = WorksheetFunction.Radians(rtopa(EndPoint(0) - StPoint(0), EndPoint(1) - StPoint(1)))
    Case "SC", "CC", "TC"     'Draw a circular curve
        StPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex).Chainage) / DrawXScale
        StPoint(2) = 0
        EndPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex + 1).Chainage) / DrawXScale
        EndPoint(2) = 0
        MidPoint(0) = (StPoint(0) + EndPoint(0)) / 2
        MidPoint(2) = 0
        MidPoint1(0) = (StPoint(0) + EndPoint(0)) / 2
        MidPoint1(2) = 0
            DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            If Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6) / 3600 < Mid(Ha(CurrentIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex).Azimuth, 8, 6) / 3600 Then
                StPoint(1) = InsertPoint(1) + DrawYAmplitude * 2 - 2
                EndPoint(1) = InsertPoint(1) + DrawYAmplitude * 2 - 2
                MidPoint(1) = StPoint(1) + 1    'Text Y value for a right-opening circle
                MidPoint1(1) = MidPoint(1) - 3
            Else
                StPoint(1) = InsertPoint(1) + 2
                EndPoint(1) = InsertPoint(1) + 2
                MidPoint(1) = StPoint(1) + 1 'Text Y value for a left-opening circle
                MidPoint1(1) = MidPoint(1) - 3
            End If
            WW = 0
        Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
        anObj.color = acBlue  'Circle uses color 5
        Set anObj = ThisDrawing.ModelSpace.AddText("L=" & Format(Trim(Ha(CurrentIndex).length), "0.000"), MidPoint, 1.25) '<<<<<<Add text
        anObj.color = acYellow
        anObj.HorizontalAlignment = 1
        anObj.Move InsertPoint, MidPoint
        Set anObj = ThisDrawing.ModelSpace.AddText("R=" & Format(Trim(Ha(CurrentIndex).RadiusCurveType), "0.000"), MidPoint, 1.25) '<<<<<<Add R text
        anObj.color = acYellow
        anObj.HorizontalAlignment = 1
        anObj.Move InsertPoint, MidPoint1
        anObj.Rotation = WorksheetFunction.Radians(rtopa(EndPoint(0) - StPoint(0), EndPoint(1) - StPoint(1)))
        
Case "CS"
        If Ha(CurrentIndex + 1).TSC = "SC" Then
            StPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex).Chainage) / DrawXScale
            StPoint(2) = 0
            EndPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex + 1).Chainage) / DrawXScale
            EndPoint(2) = 0
                DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
                MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
                ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
                amzz = cdms(DD, MM, ss)
                If Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6) / 3600 < Mid(Ha(CurrentIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex).Azimuth, 8, 6) / 3600 Then
                    StPoint(1) = InsertPoint(1) + DrawYAmplitude * 2 - 2
                    EndPoint(1) = InsertPoint(1) + DrawYAmplitude * 1.5
                Else
                    StPoint(1) = InsertPoint(1) + 0 + 2
                    EndPoint(1) = InsertPoint(1) + DrawYAmplitude / 2
                End If
            Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
            anObj.color = acCyan
        Else
            StPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex).Chainage) / DrawXScale
            StPoint(2) = 0
            EndPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex + 1).Chainage) / DrawXScale
            EndPoint(1) = InsertPoint(1) + DrawYAmplitude
            EndPoint(2) = 0
            MidPoint(0) = (StPoint(0) + EndPoint(0)) / 2
            MidPoint(2) = 0
            MidPoint1(0) = (StPoint(0) + EndPoint(0)) / 2
            MidPoint1(2) = 0
                DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
                MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
                ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
                amzz = cdms(DD, MM, ss)
                If Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6) / 3600 < Mid(Ha(CurrentIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentIndex).Azimuth, 8, 6) / 3600 Then
                    StPoint(1) = InsertPoint(1) + DrawYAmplitude * 2 - 2
                    MidPoint(1) = (EndPoint(1) - StPoint(1)) / 2 + StPoint(1) + 1
                    MidPoint1(1) = MidPoint(1) - 3
                Else
                    StPoint(1) = InsertPoint(1) + 0 + 2
                    MidPoint(1) = (EndPoint(1) - StPoint(1)) / 2 + StPoint(1) + 1
                    MidPoint1(1) = MidPoint(1) - 3
                End If
            Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
            anObj.color = acMagenta 'Spiral uses color 6
            Set anObj = ThisDrawing.ModelSpace.AddText("L=" & Format(Trim(Ha(CurrentIndex).length), "0.000"), MidPoint, 1.25) '<<<<<<Add text
            anObj.color = acYellow
            anObj.HorizontalAlignment = 1
            anObj.Move InsertPoint, MidPoint
            anObj.Rotation = WorksheetFunction.Radians(rtopa(EndPoint(0) - StPoint(0), EndPoint(1) - StPoint(1)))
            Set anObj = ThisDrawing.ModelSpace.AddText("RL=" & Format(Trim(Ha(CurrentIndex - 1).RadiusCurveType * Ha(CurrentIndex).length), "0.000"), MidPoint, 1.25) '<<<<<<Add text
            anObj.color = acYellow
            anObj.HorizontalAlignment = 1
            anObj.Move InsertPoint, MidPoint1
            anObj.Rotation = WorksheetFunction.Radians(rtopa(EndPoint(0) - StPoint(0), EndPoint(1) - StPoint(1)))
        End If
    Case Else
    End Select
        StPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex).Chainage) / DrawXScale
        StPoint(1) = InsertPoint(1)
        StPoint(2) = 0
        EndPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex).Chainage) / DrawXScale
        EndPoint(1) = InsertPoint(1) + DrawYAmplitude * 2
        EndPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
        anObj.color = acWhite

    Next
        StPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex).Chainage) / DrawXScale
        StPoint(1) = InsertPoint(1)
        StPoint(2) = 0
        EndPoint(0) = InsertPoint(0) + Val(Ha(CurrentIndex).Chainage) / DrawXScale
        EndPoint(1) = InsertPoint(1) + DrawYAmplitude * 2
        EndPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
End Sub

Private Sub CreateProfileScheme()
    Dim StPoint(0 To 2) As Double
    Dim EndPoint(0 To 2) As Double
    Dim MidPoint(0 To 2) As Double
    Dim MidPoint1(0 To 2) As Double
    
    Dim GradientPoint(0 To 2) As Double
    Dim CurveDataPoint(0 To 2) As Double
    
    InsertPoint(0) = 0
    InsertPoint(1) = InsertPoint(1) - DrawYAmplitude * 2
    InsertPoint(2) = 0
    DrawXScale = 1
    DrawYAmplitude = 8

            StPoint(2) = 0
            EndPoint(2) = 0
For a = 0 To VAQuantity - 2
    If IsNumeric(VA(a).eli) Then
        ReDim pts(0 To 8) As Double
    
        
        RR = Val(VA(a).KValue) * 100
        If RR <> 0 Then
                pts(0) = InsertPoint(0) + Val(VA(a - 1).Chainage) / DrawXScale
                pts(6) = InsertPoint(0) + Val(VA(a + 1).Chainage) / DrawXScale
                pts(3) = (pts(0) + pts(6)) / 2
                pts(2) = 0
                pts(5) = 0
                pts(8) = 0
            If RR > 0 Then
                pts(1) = InsertPoint(1) + DrawYAmplitude
                pts(4) = InsertPoint(1) - DrawYAmplitude * 0.24
                pts(7) = InsertPoint(1) + DrawYAmplitude
                MidPoint(1) = pts(4)
            Else
                pts(1) = InsertPoint(1)
                pts(4) = InsertPoint(1) + DrawYAmplitude * 1.24
                pts(7) = InsertPoint(1)
                MidPoint(1) = -4 * pts(4)
            End If
        End If
        Set anObj = ThisDrawing.ModelSpace.AddPolyline(pts)
        anObj.color = acGreen
        anObj.Type = acCubicSplinePoly
        
        
        MidPoint(0) = pts(3)
        
        MidPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText("LVC= " & Format(pts(6) - pts(0), "0.000"), MidPoint, 1.25) '<<Add text<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<
            anObj.color = acYellow
            anObj.HorizontalAlignment = 1
            anObj.Move InsertPoint, MidPoint
        
        MidPoint1(0) = pts(3)
        MidPoint1(1) = MidPoint(1) - 3
        MidPoint1(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText("R= " & Format(Val(VA(a).KValue * 100), "0.000"), MidPoint1, 1.25) '<<Add text<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<
            anObj.color = acYellow
            anObj.HorizontalAlignment = 1
            anObj.Move InsertPoint, MidPoint1
        

        StPoint(0) = pts(0)
        StPoint(1) = InsertPoint(1)
        StPoint(2) = 0
        EndPoint(0) = pts(0)
        EndPoint(1) = InsertPoint(1) + DrawYAmplitude
        EndPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
        anObj.color = acWhite
        



        ' Mark Curve data
'        GradientPoint(0) = (StPoint(0) + EndPoint(0)) / 2
'        GradientPoint(1) = InsertPoint(1) + DrawYAmplitude * 1.15
'        GradientPoint(2) = 0
'
'        Set anObj = ThisDrawing.ModelSpace.InsertBlock(GradientPoint, "CurveData", 1, 1, 1, 0)
'        attribs = anObj.GetAttributes
'        Set attref = attribs(2)
'        attref.TextString = "CH = " + Format(Val(VA(a).Chainage), "0+000.000")
'        Set attref = attribs(1)
'        attref.TextString = "EL = " + Format(Val(VA(a).eli), "0.000")
'        Set attref = attribs(0)
'        attref.TextString = "R = " + Format(RR, "0.000")
        
        
    Else
        If Not IsNumeric(VA(a + 1).eli) Then
            StPoint(0) = InsertPoint(0) + Val(VA(a).Chainage) / DrawXScale
            EndPoint(0) = InsertPoint(0) + Val(VA(a + 1).Chainage) / DrawXScale
            
        If VA(a + 1).Grade > 0 Then
            StPoint(1) = InsertPoint(1)
            EndPoint(1) = InsertPoint(1) + DrawYAmplitude
            MidPoint(1) = (StPoint(1)) + EndPoint(1) / 2 + StPoint(1) - 8 + 12 + 1
        Else
            If VA(a + 1).Grade = 0 Then
                StPoint(1) = InsertPoint(1) + DrawYAmplitude / 2
                EndPoint(1) = InsertPoint(1) + DrawYAmplitude / 2
                MidPoint(1) = (StPoint(1)) + EndPoint(1) / 2 + StPoint(1) - 8 + 6 + 1
            Else
                StPoint(1) = InsertPoint(1) + DrawYAmplitude
                EndPoint(1) = InsertPoint(1)
                MidPoint(1) = (StPoint(1)) + EndPoint(1) / 2 + StPoint(1) - 8 + 1
            End If
            
        End If
        Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
        anObj.color = acRed
        
        MidPoint(0) = (StPoint(0) + EndPoint(0)) / 2
        
        MidPoint(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText("L= " & Format(EndPoint(0) - StPoint(0), "0.000"), MidPoint, 1.25) '<<Add text<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<
            anObj.color = acYellow
            anObj.HorizontalAlignment = 1
            anObj.Move InsertPoint, MidPoint
            anObj.Rotation = WorksheetFunction.Radians(rtopa(EndPoint(0) - StPoint(0), EndPoint(1) - StPoint(1)))
        
        MidPoint1(0) = (StPoint(0) + EndPoint(0)) / 2
        MidPoint1(1) = MidPoint(1) - 3
        MidPoint1(2) = 0
        Set anObj = ThisDrawing.ModelSpace.AddText("G= " + Format(Val(VA(a + 1).Grade), "0.000") + "%", MidPoint1, 1.25) '<<Add text<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<
            anObj.color = acYellow
            anObj.HorizontalAlignment = 1
            anObj.Move InsertPoint, MidPoint1
            anObj.Rotation = WorksheetFunction.Radians(rtopa(EndPoint(0) - StPoint(0), EndPoint(1) - StPoint(1)))
            
            
        ' Mark Gradient
''''        GradientPoint(0) = (StPoint(0) + EndPoint(0)) / 2
''''        GradientPoint(1) = InsertPoint(1) + DrawYAmplitude * 0.6
''''        GradientPoint(2) = 0
          
''''        Set anObj = ThisDrawing.ModelSpace.InsertBlock(GradientPoint, "GradientData", 0.5, 0.5, 0.5, 0)
''''        attribs = anObj.GetAttributes
''''        Set attref = attribs(0)
''''        attref.TextString = "G = " + Format(Val(VA(a + 1).Grade), "0.000") + "%"
        
        
        
            StPoint(0) = StPoint(0)
            StPoint(1) = InsertPoint(1)
            StPoint(2) = 0
            EndPoint(0) = StPoint(0)
            EndPoint(1) = InsertPoint(1) + DrawYAmplitude
            EndPoint(2) = 0
            Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
            anObj.color = acWhite
            
            
        End If
    End If
Next
            StPoint(0) = InsertPoint(0) + Val(VA(VAQuantity - 1).Chainage) / DrawXScale
            StPoint(1) = InsertPoint(1)
            StPoint(2) = 0
            EndPoint(0) = InsertPoint(0) + Val(VA(VAQuantity - 1).Chainage) / DrawXScale
            EndPoint(1) = InsertPoint(1) + DrawYAmplitude
            EndPoint(2) = 0
            Set anObj = ThisDrawing.ModelSpace.AddLine(StPoint, EndPoint)
            anObj.color = acWhite
End Sub

Private Sub CommandButton5_Click()
    Dim insPoint(0 To 2) As Double
    
    insPoint(1) = -300
    insPoint(2) = 0
    For a = 275000 To 346000 Step 1000
    insPoint(0) = a + 30
        
        Set anObj = ThisDrawing.ModelSpace.AddText(Format(a / 1000, "0") + "KM", insPoint, 50)
        anObj.ScaleFactor = 0.75
        anObj.color = acGreen
    Next
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    ' SetUp INI
Dim fso
'Set fso = CreateObject("Scripting.FileSystemObject")

'   If fso.FileExists( ProgramPath+"\ini\CreatePlanProfile.ini") Then
'        Open  ProgramPath+"\ini\CreatePlanProfile.ini" For Input As #2
'            Line Input #2, tempstr
'            TextBox1.Text = tempstr
'            Line Input #2, tempstr
'            TextBox2.Text = tempstr
'            Line Input #2, tempstr
'            TextBox3.Text = tempstr
'            Line Input #2, tempstr
'            TextBox4.Text = tempstr
'            Line Input #2, tempstr
'            TextBox5.Text = tempstr
'            Line Input #2, tempstr
'            TextBox6.Text = tempstr
'            Line Input #2, tempstr
'            TextBox7.Text = tempstr
'        Close #2
'   End If

End Sub

Private Sub UserForm_Terminate()
'Open  ProgramPath+"\ini\CreatePlanProfile.ini" For Output As #1
'Print #1, TextBox1.Text
'Print #1, TextBox2.Text
'Print #1, TextBox3.Text
'Print #1, TextBox4.Text
'Print #1, TextBox5.Text
'Print #1, TextBox6.Text
'Print #1, TextBox7.Text
'Close #1
End Sub

'loadAD
Sub loadAD()
    index = 0
    Open AL_ANSIPath(TextBox1.Text) For Random As #1 Len = Len(Ha(1))
    Do
        Get #1, , Ha(index)
    index = index + 1
    Loop Until EOF(1)
    Close #1
    HAQuantity = index - 1
End Sub

'loadVAD
Sub loadVAD()
    index = 0
    Open AL_ANSIPath(TextBox2.Text) For Random As #1 Len = Len(VA(1))
    Do
        Get #1, , VA(index)
        index = index + 1
    Loop Until EOF(1)
    Close #1
    VAQuantity = index - 1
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

Function CalElevation(ch)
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
            CalElevation = SYVL(Val(VA(CurrentIndex - 1).Chainage), _
                        Val(VA(CurrentIndex - 1).Grade), _
                        Val(VA(CurrentIndex + 1).Grade), _
                        Val(VA(CurrentIndex).eli), _
                        Val(VA(CurrentIndex).LVC), _
                        ch _
                        )
    Else
        If IsNumeric(VA(CurrentIndex + 1).eli) Then
            'syvl
            CalElevation = SYVL(Val(VA(CurrentIndex).Chainage), _
                        Val(VA(CurrentIndex).Grade), _
                        Val(VA(CurrentIndex + 2).Grade), _
                        Val(VA(CurrentIndex + 1).eli), _
                        Val(VA(CurrentIndex + 1).LVC), _
                        ch _
                        )
        Else
            'TVL(ASTA, S, ELI, PSTA)
            CalElevation = TVL(Val(VA(CurrentIndex).Chainage), _
                        Val(VA(CurrentIndex).Grade), _
                        Val(VA(CurrentIndex).Elevation), _
                        ch _
                        )
        End If
    End If
End Function
