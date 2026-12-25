
Private Sub ListBox1_Click()
Dim layername As AcadLayer
For Each layername In ThisDrawing.Layers
    Select Case (layername.name)
    Case ListBox1.Text
    layername.LayerOn = True
    Case Else
    layername.LayerOn = False
    End Select
Next
ThisDrawing.Regen (True)
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
Dim layername As AcadLayer
For Each layername In ThisDrawing.Layers
ListBox1.AddItem layername.name
ListBox2.AddItem layername.LayerOn
Next
End Sub

Private Sub UserForm_Terminate()
Dim layername As AcadLayer
a = 0
For Each layername In ThisDrawing.Layers
    layername.LayerOn = ListBox2.List(a)
    a = a + 1
Next
ThisDrawing.Regen (True)
End Sub
