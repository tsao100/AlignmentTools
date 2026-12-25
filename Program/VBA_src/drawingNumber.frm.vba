Private Sub CommandButton1_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant
drawingNumber.Hide
Set sset = ThisDrawing.SelectionSets.Add("Blocks")
    sset.SelectOnScreen
For Each element In sset
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
        
            'Drawing no.
            Set attref = attribs(12)
           pt = element.InsertionPoint
           attref.TextString = TextBox2.Text + Format(Val(TextBox3.Text) + pt(0), "000")
            Set attref = attribs(14)
           attref.TextString = TextBox2.Text + Format(Val(TextBox3.Text) + pt(0), "000")
            Set attref = attribs(15)
            strnoslash = ""
            For a = 1 To Len(TextBox2.Text)
             If Mid(TextBox2, a, 1) <> "/" Then
                strnoslash = strnoslash + Mid(TextBox2, a, 1)
             End If
            Next
           attref.TextString = strnoslash + Format(Val(TextBox3.Text) + pt(0), "000") + ".DWG"
        
        End If
    Case Else
    End Select
Next
drawingNumber.show
End Sub


Private Sub CommandButton11_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        

            attribs = element.GetAttributes
'           pt = element.InsertionPoint
'            If TextBox17.Text = "" Then
'                pageSheets = ""
'            Else
'              pageSheets = " (" + Format(Int(pt(0)) + Val(TextBox16.Text), "0") + "/" + TextBox17.Text + ")"
'            End If
        
            'Package no.
            Set attref = attribs(2)
           attref.TextString = TextBox15.Text
            Set attref = attribs(3)
           attref.TextString = TextBox14.Text
           ' + pageSheets
        
        End If
    Case Else
    End Select
Next

End Sub

Private Sub CommandButton12_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        

            attribs = element.GetAttributes
            Set attref = attribs(13)
           attref.TextString = TextBox18.Text
        End If
    Case Else
    End Select
Next

End Sub

Private Sub CommandButton13_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DSL_ADVANCE_A2" Then
        

            attribs = element.GetAttributes
           pt = element.InsertionPoint
'            If TextBox17.Text = "" Then
'                pageSheets = ""
'            Else
'              pageSheets = " (" + Format(Int(pt(0)) + Val(TextBox16.Text), "0") + "/" + TextBox17.Text + ")"
'            End If
        
            'Package no.
            Set attref = attribs(0)
           attref.TextString = Format(Int(pt(0)) + Val(TextBox16.Text), "0")
            Set attref = attribs(1)
           attref.TextString = TextBox17.Text
           ' + pageSheets
        
        End If
    Case Else
    End Select
Next

End Sub

Private Sub CommandButton14_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then


            attribs = element.GetAttributes

'            Set attref = attribs(7)
'           attref.TextString = "28 OCT. 2003"
'            Set attref = attribs(17)
'           attref.TextString = "28 OCT. 2003 09:30"
'
            a = 13 + 5 * 8
            Set attref = attribs(a)
           attref.TextString = "A3"
            Set attref = attribs(a + 1)
           attref.TextString = "RELEASED 'HOLD' " + vbCr + "123"
            Set attref = attribs(a + 2)
           attref.TextString = "K.M."
            Set attref = attribs(a + 3)
           attref.TextString = "OCT2003"
            Set attref = attribs(a + 4)
           attref.TextString = "P.J."

           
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

Private Sub CommandButton2_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
            
        
            'Chainage range
            Set attref = attribs(4)
           pt = element.InsertionPoint
           
            If TextBox17.Text = "" Then
                pageSheets = ""
            Else
              pageSheets = " (" + Format(Int(pt(0)) + Val(TextBox16.Text), "0") + "/" + TextBox17.Text + ")"
            End If
           attref.TextString = Format(Val(TextBox12.Text) + Int(pt(0)) * Val(TextBox13.Text), "0+000") + " ~ " + Format(Val(TextBox12.Text) + Int(pt(0) + 1) * Val(TextBox13.Text), "0+000") + pageSheets
            Set attref = attribs(5)
           pt = element.InsertionPoint
           attref.TextString = Format(Val(TextBox12.Text) + Int(pt(0)) * Val(TextBox13.Text), "0+000") + AL_TO("out.chainageTo") + Format(Val(TextBox12.Text) + Int(pt(0) + 1) * Val(TextBox13.Text), "0+000") + pageSheets
        
        End If
    Case Else
    End Select
Next
End Sub

Private Sub CommandButton3_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
        
            'Package no.
            Set attref = attribs(0)
           attref.TextString = "CONTRACT " + TextBox1.Text
            Set attref = attribs(1)
           attref.TextString = TextBox1.Text + AL_TO("out.packageSuffix")
        
        End If
    Case Else
    End Select
Next

End Sub

Private Sub CommandButton4_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
        
            'Package no.
            Set attref = attribs(8)
           attref.TextString = TextBox5.Text
        
        End If
    Case Else
    End Select
Next
End Sub
Private Sub CommandButton5_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
        
            'Package no.
            Set attref = attribs(9)
           attref.TextString = TextBox6.Text
        
        End If
    Case Else
    End Select
Next
End Sub
Private Sub CommandButton6_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
        
            'Package no.
            Set attref = attribs(10)
           attref.TextString = TextBox7.Text
        
        End If
    Case Else
    End Select
Next
End Sub
Private Sub CommandButton7_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
        
            'Package no.
            Set attref = attribs(11)
           attref.TextString = TextBox8.Text
        
        End If
    Case Else
    End Select
Next
End Sub

Private Sub CommandButton8_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
        
            'Scale
            Set attref = attribs(6)
           attref.TextString = TextBox9.Text
        
        End If
    Case Else
    End Select
Next
End Sub
Private Sub CommandButton9_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
        
            'Date
            Set attref = attribs(7)
           attref.TextString = TextBox10.Text
        
        End If
    Case Else
    End Select
Next
End Sub
Private Sub CommandButton10_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
Dim pt As Variant


For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
        
            'Print date
            Set attref = attribs(17)
           attref.TextString = TextBox11.Text
        
        End If
    Case Else
    End Select
Next
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    Dim fso
    Set fso = CreateObject("Scripting.FileSystemObject")
    If (fso.FileExists(ProgramPath + "\ini\drawingnumber.ini")) Then
        Open AL_ANSIPath(ProgramPath + "\ini\drawingnumber.ini") For Input As #1
            Line Input #1, tempstr
            TextBox1.Text = tempstr
            Line Input #1, tempstr
            TextBox2.Text = tempstr
            Line Input #1, tempstr
            TextBox3.Text = tempstr
            Line Input #1, tempstr
            TextBox4.Text = tempstr
            Line Input #1, tempstr
            TextBox5.Text = tempstr
            Line Input #1, tempstr
            TextBox6.Text = tempstr
            Line Input #1, tempstr
            TextBox7.Text = tempstr
            Line Input #1, tempstr
            TextBox8.Text = tempstr
            Line Input #1, tempstr
            TextBox9.Text = tempstr
            Line Input #1, tempstr
            TextBox10.Text = tempstr
            Line Input #1, tempstr
            TextBox11.Text = tempstr
            Line Input #1, tempstr
            TextBox12.Text = tempstr
            Line Input #1, tempstr
            TextBox13.Text = tempstr
            Line Input #1, tempstr
            TextBox14.Text = tempstr
            Line Input #1, tempstr
            TextBox15.Text = tempstr
            Line Input #1, tempstr
            TextBox16.Text = tempstr
            Line Input #1, tempstr
            TextBox17.Text = tempstr
            Line Input #1, tempstr
            TextBox18.Text = tempstr
        Close #1
    End If
End Sub
    
Private Sub UserForm_Terminate()
    Open AL_ANSIPath(ProgramPath + "\ini\drawingnumber.ini") For Output As #1
    Print #1, TextBox1.Text
    Print #1, TextBox2.Text
    Print #1, TextBox3.Text
    Print #1, TextBox4.Text
    Print #1, TextBox5.Text
    Print #1, TextBox6.Text
    Print #1, TextBox7.Text
    Print #1, TextBox8.Text
    Print #1, TextBox9.Text
    Print #1, TextBox10.Text
    Print #1, TextBox11.Text
    Print #1, TextBox12.Text
    Print #1, TextBox13.Text
    Print #1, TextBox14.Text
    Print #1, TextBox15.Text
    Print #1, TextBox16.Text
    Print #1, TextBox17.Text
    Print #1, TextBox18.Text
    Close #1
End Sub
