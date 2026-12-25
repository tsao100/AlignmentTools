Dim LineAngle As Double
Dim lineObj As AcadObject
Dim pt As Variant
Dim BasePt As Variant
Dim IntervalValue As Double

Private Sub CommandButton2_Click()
    LineAngle = LineAngle - IntervalValue
    TextBox1.Value = dms(LineAngle)
    lineObj.Rotate BasePt, WorksheetFunction.Radians(IntervalValue)
ThisDrawing.Regen (True)
End Sub

Private Sub CommandButton3_Click()
    LineAngle = LineAngle + IntervalValue
    TextBox1.Value = dms(LineAngle)
    lineObj.Rotate BasePt, WorksheetFunction.Radians(-IntervalValue)
ThisDrawing.Regen (True)
End Sub


Private Sub CommandButton4_Click()
Me.Hide
    ThisDrawing.Utility.GetEntity lineObj, pt, Chr(13) & AL_T("prm.selectALine")
    LineAngle = amz(WorksheetFunction.Degrees(lineObj.Angle))
    TextBox1.Value = dms(LineAngle)
    BasePt = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.basePoint"))
Me.show
End Sub

Private Function dms(Angle)
    deg = Int(Angle)
    minu = Int((Angle - deg) * 60)
    sec = ((Angle - deg) * 60 - minu) * 60
    dms = Format(str(deg), "000") + "-" + Format(str(minu), "00") + "-" + Format(str(sec), "00.00000")
End Function

Private Sub OptionButton1_Click()
    IntervalValue = 100
End Sub
Private Sub OptionButton2_Click()
    IntervalValue = 10
End Sub
Private Sub OptionButton3_Click()
    IntervalValue = 1
End Sub
Private Sub OptionButton4_Click()
    IntervalValue = 10 / 60#
End Sub
Private Sub OptionButton5_Click()
    IntervalValue = 1 / 60#
End Sub
Private Sub OptionButton6_Click()
    IntervalValue = 10 / 3600#
End Sub
Private Sub OptionButton7_Click()
    IntervalValue = 1 / 3600#
End Sub
Private Sub OptionButton8_Click()
    IntervalValue = 0.1 / 3600#
End Sub
Private Sub OptionButton9_Click()
    IntervalValue = 0.01 / 3600#
End Sub
Private Sub OptionButton10_Click()
    IntervalValue = 0.001 / 3600#
End Sub
Private Sub OptionButton11_Click()
    IntervalValue = 0.0001 / 3600#
End Sub
Private Sub OptionButton12_Click()
    IntervalValue = 0.00001 / 3600#
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    IntervalValue = 0.001 / 3600#
End Sub
