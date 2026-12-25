Private Sub CommandButton1_Click()
    ListBox1.AddItem
    For a = ListBox1.ListCount - 2 To ListBox1.ListIndex Step -1
        ListBox1.List(a + 1, 0) = ListBox1.List(a, 0)
        ListBox1.List(a + 1, 1) = ListBox1.List(a, 1)
    Next
    ListBox1.List(ListBox1.ListIndex, 0) = 0
    ListBox1.List(ListBox1.ListIndex, 1) = 0
End Sub

Private Sub CommandButton2_Click()
    Dim c
    c = Split(TextBox1.Value, ",")
    ListBox1.List(ListBox1.ListIndex, 0) = Val(c(0))
    ListBox1.List(ListBox1.ListIndex, 1) = Val(c(1))
End Sub

Private Sub CommandButton3_Click()
    ListBox1.RemoveItem ListBox1.ListIndex
End Sub

Private Sub ListBox1_Click()
    TextBox1.Text = Trim(str(ListBox1.List(ListBox1.ListIndex, 0))) + ", " + Trim(str(ListBox1.List(ListBox1.ListIndex, 1)))
End Sub

Private Sub routeList_Click()
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    mypath = ProgramPath + "\AlignmentTools\DataTable\"  ' Specify the path.
    Dim XDoc As DOMDocument, root As Object, elem As Object
    Set XDoc = CreateObject("MSXML2.DOMDocument")
'    Set root = XDoc.createElement("RFSpacing")
'    XDoc.appendChild root
     
    XDoc.Load mypath + "RFSpacingRule.xml"
    
    Set Route = XDoc.SelectSingleNode("./RFSpacing/route[@name='" + routeList.Value + "']")
    
    c = Split(Route.LastChild.Text, vbLf) 'Saved with vbCrLf but only vbLf remains after reading back
    
    ReDim arr(1 To UBound(c) + 1, 1 To 2)
    
    For a = 0 To UBound(c)
        d = Split(c(a), ",")
        arr(a + 1, 1) = Val(d(0))
        arr(a + 1, 2) = Val(d(1))
    Next
    
    With ListBox1
        .Clear
        .ColumnCount = 2
        .List = arr
    End With

End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")

    ListBox2.AddItem
    ListBox2.List(0, 0) = AL_T("lst.radius")
    ListBox2.List(0, 1) = AL_T("lst.basePlateSpacing")
    
    ReDim arr(1 To 3, 1 To 2)

    arr(1, 1) = 999999
    arr(1, 2) = 0
    arr(2, 1) = 800
    arr(2, 2) = 750
    arr(3, 1) = 0
    arr(3, 2) = 0


    With ListBox1
        .Clear
        .ColumnCount = 2
        .List = arr
    End With
    
    mypath = ProgramPath + "\AlignmentTools\DataTable\"  ' Specify the path.
    Dim XDoc As DOMDocument, root As Object, elem As Object
    Set XDoc = CreateObject("MSXML2.DOMDocument")
    XDoc.Load mypath + "RFSpacingRule.xml"
    
    Set Routes = XDoc.SelectNodes("./RFSpacing/route")
    Dim Line As IXMLDOMElement
    
    For Each Line In Routes
        routeList.AddItem Line.getAttribute("name")
    Next
    
    
End Sub
