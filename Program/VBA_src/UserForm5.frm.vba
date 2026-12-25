Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
'Open "C:\Program Files\AutoCAD 2002\acad2002.cfg" For Input As #1
'Do
'    Line Input #1, tempstr
'    If Mid(tempstr, 1, 9) = "PlotterId" Then
'        ComboBox1.AddItem Mid(tempstr, 11)
'    End If
'Loop Until EOF(1)
'Close
''''Open  ProgramPath+"\ini\printdwg.ini" For Input As #1
''''Line Input #1, tempstr
''''TextBox1.Text = tempstr
''''Line Input #1, tempstr
''''ComboBox1.Text = tempstr
''''Close #1
End Sub
Private Sub TextBox1_Change()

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

Private Sub CommandButton2_Click()
Dim newValue(0 To 1) As Double
Dim a  As Double
a = Val(TextBox1.Text) - 1
newValue(0) = -6
newValue(0) = -6
Me.Hide
For a = Val(TextBox1.Text) - 1 To ListBox1.ListCount - 1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)
    

    
    ThisDrawing.SendCommand "bplot2" & vbCr
    'ComboBox1.Text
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

Private Sub ListBox1_Click()

End Sub

Private Sub UserForm_Terminate()

End Sub
