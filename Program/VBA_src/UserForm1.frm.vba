Private Sub CommandButton1_Click()
    Dim minExt As Variant
    Dim maxExt As Variant
    Dim p3(0 To 2) As Double
    Dim p1(0 To 2) As Double
    p1(0) = 0
    p1(1) = 0
    p1(2) = 0
    UserForm1.Hide
        On Error Resume Next
    p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
    p3(1) = p2(1) - 1
    p3(2) = 0
    For a = 2 To ThisDrawing.Blocks.Count - 1
    If Err <> 0 Then
    UserForm1.show
    Else
    Set anObj = ThisDrawing.ModelSpace.InsertBlock(p2, ThisDrawing.Blocks(a).name, 1, 1, 0)
    p3(0) = p2(0) - 0.75
    Set anobj2 = ThisDrawing.ModelSpace.AddText(ThisDrawing.Blocks(a).name, p2, 0.1)
    anobj2.HorizontalAlignment = acHorizontalAlignmentCenter
    anobj2.Move p1, p2
    anObj.GetBoundingBox minExt, maxExt
    If (maxExt(0) - minExt(0)) <> 0 Then
    anObj.ScaleEntity p2, 1 / (maxExt(0) - minExt(0))
    End If
    p2(0) = p2(0) + 1.5
    End If
Next
End Sub

Private Sub CommandButton2_Click()
    Dim sset As AcadSelectionSet
    Dim objs(0 To 0) As AcadBlock
    UserForm1.Hide
    Set sset = ThisDrawing.ActiveSelectionSet
'        On Error Resume Next
    p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
    For a = 2 To ThisDrawing.Blocks.Count - 1
    Set anObj = ThisDrawing.ModelSpace.InsertBlock(p2, ThisDrawing.Blocks(a).name, 1, 1, 0)
'    Set objs(0) = anobj
    ThisDrawing.ActiveSelectionSet.Select acSelectionSetLast
    If Mid(ThisDrawing.Blocks(a).name, 1, 1) = "*" Then
    ThisDrawing.Wblock ProgramPath + "\AlignmentTools\Program\Blocks\" + Mid(ThisDrawing.Blocks(a).name, 2), ThisDrawing.ActiveSelectionSet
    Else
    ThisDrawing.Wblock ProgramPath + "\AlignmentTools\Program\Blocks\" + ThisDrawing.Blocks(a).name, ThisDrawing.ActiveSelectionSet
    End If
    ThisDrawing.ActiveSelectionSet.Clear
    anObj.Erase
    Next
    UserForm1.show
End Sub

Private Sub CommandButton3_Click()
Me.Hide
    Dim pts(0 To 8) As Double
    Dim aPline As AcadPolyline
    
    pts(0) = 0
    pts(1) = 0
    pts(2) = 0
    pts(3) = 5
    pts(4) = 5
    pts(5) = 0
    
    Set aPline = ThisDrawing.ModelSpace.AddPolyline(pts)
    ThisDrawing.Utility.InitializeUserInput 128, "x"
    Do
        On Error Resume Next
        pt = ThisDrawing.Utility.GetPoint(, "\nPoint: ")
        If Err Then Exit Do
        aPline.Coordinate(2) = pt
    Loop
Me.show
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")

End Sub
