Dim old

Private Sub ComboBox1_Change()

End Sub



Private Sub CommandButton1_Click()
ComboBox1.IMEMode = 0

End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
old = ComboBox1.IMEMode
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
CommandButton1.SetFocus
CommandButton1.Caption = Format(ComboBox1.IMEMode, "0")
'ComboBox1.SetFocus
End Sub

Private Sub UserForm_Terminate()
ComboBox1.IMEMode = old
End Sub
