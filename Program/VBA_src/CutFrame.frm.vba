Private Sub CommandButton1_Click()
Me.Hide
    Dim zcenter(0 To 2) As Double
    Dim ptg1(0 To 2, 1 To 30) As Double
    Dim ptg2(0 To 2, 1 To 30) As Double
    Dim pt1(0 To 2) As Double
    Dim pt2(0 To 2) As Double
    Dim sset As AcadSelectionSet
    Dim minExt As Variant
    Dim maxExt As Variant
    Dim fq As Integer
    
    Set sset = ThisDrawing.SelectionSets.Add("drawings")
    fq = 0
    
For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
            element.GetBoundingBox minExt, maxExt
            fq = fq + 1
            ptg1(0, fq) = minExt(0)
            ptg1(1, fq) = minExt(1)
            ptg1(2, fq) = 0
            ptg2(0, fq) = maxExt(0)
            ptg2(1, fq) = maxExt(1)
            ptg2(2, fq) = 0
            
        End If
    Case Else
    End Select
Next
    For a = 1 To fq
        zcenter(0) = (ptg1(0, a) + ptg2(0, a)) / 2
        zcenter(1) = (ptg1(1, a) + ptg2(1, a)) / 2
        zcenter(2) = 0
        
        pt1(0) = ptg1(0, a)
        pt1(1) = ptg1(1, a)
        pt1(2) = ptg1(2, a)
        pt2(0) = ptg2(0, a)
        pt2(1) = ptg2(1, a)
        pt2(2) = ptg2(2, a)
            ThisDrawing.ActivePViewport.ZoomCenter zcenter, 1
            
            sset.Select acSelectionSetCrossing, pt2, pt1
            
            ThisDrawing.Wblock ProgramPath + "\AlignmentTools\Output\d" + Format(Int(pt1(0) + 1), "000") + ".dwg", sset
            sset.Clear
    Next
Unload Me
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
End Sub
