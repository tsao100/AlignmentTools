


Private Sub CommandButton1_Click()
      Dim FileNames As Variant
      Dim msg As String
      Dim i As Integer
      Set xls = GetObject(, "Excel.Application")
      FileNames = xls.Application.GetOpenFileName("AutoCAD Files (*.dwg), *.dwg", MultiSelect:=True)
      If IsArray(FileNames) Then
          For i = LBound(FileNames) To UBound(FileNames)
               ListBox1.AddItem FileNames(i)
          Next i
      Else
          MsgBox "No files were selected."
      End If
End Sub

Private Sub CommandButton10_Click()
Dim newValue(0 To 1) As Double
Dim a  As Double
a = Val(TextBox1.Text) - 1
newValue(0) = -6
newValue(0) = -6
Me.Hide
For a = Val(TextBox1.Text) - 1 To ListBox1.ListCount - 1
    ListBox1.Selected(a) = True
    ThisDrawing.Application.Documents.Open ListBox1.List(a)
    
    DoEvents


    ThisDrawing.SendCommand "bplot2" & vbCr

'                Call DetachXref
'                ThisDrawing.PurgeAll
'                ThisDrawing.Save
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
Sub DetachXref()
'Detach the xref files

    For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        Dim name As String
        name = "North"
        If element.name = name Then
            ThisDrawing.Blocks.Item(name).Detach
        End If
    Case Else
    End Select
    Next

End Sub
Private Sub CommandButton11_Click()
Dim insPoint(0 To 2) As Double
insPoint(0) = 0
insPoint(1) = 0
insPoint(2) = 0

For a = Val(TextBox1.Text) - 1 To ListBox1.ListCount - 1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.ModelSpace.InsertBlock insPoint, ListBox1.List(a), 1, 1, 0
    ListBox1.Selected(a) = False
    
    ThisDrawing.Save
Open AL_ANSIPath(ProgramPath + "\ini\printdwg.ini") For Output As #2
    TextBox1.Text = a + 1
    Print #2, a + 2
    Print #2, ComboBox1.Text
Close #1
Next

End Sub

Private Sub CommandButton12_Click()
Open AL_ANSIPath(ProgramPath + "\dwglist.txt") For Output As #1
For a = 0 To ListBox1.ListCount - 1
        Print #1, ListBox1.List(a)
Next
Close #1
End Sub

Private Sub CommandButton13_Click()
Dim insPoint(0 To 2) As Double
insPoint(0) = 0
insPoint(1) = 0
insPoint(2) = 0

For a = Val(TextBox1.Text) - 1 To ListBox1.ListCount - 1
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\co.txt") For Append As #1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.Open ListBox1.List(a)
    ListBox1.Selected(a) = False
    
    For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "PN_1" Or element.name = "PIER-REF-MARK" Then
        
            attribs = element.GetAttributes
           tempstr = ""
            Set attref = attribs(0)
           tempstr = tempstr + attref.TextString + Chr(9)
            Set attref = attribs(1)
           tempstr = tempstr + attref.TextString
            Print #1, tempstr
        End If
    Case Else
    End Select
    Next
    
    
Open AL_ANSIPath(ProgramPath + "\ini\printdwg.ini") For Output As #2
    TextBox1.Text = a + 1
    Print #2, a + 2
    Print #2, ComboBox1.Text
Close #2
Close #1
Next

End Sub

Private Sub CommandButton17_Click()
    Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\layername.txt") For Input As #1
    Do
        Line Input #1, layername
            a = InStr(1, layername, Chr(9))
            ThisDrawing.Layers(Mid(layername, 1, a - 1)).name = "Atemp" + Mid(layername, a + 1)
'MsgBox Mid(layername, 1, a - 1) + "-->" + Mid(layername, a + 1)
    Loop Until EOF(1)
    Close #1
    For Each element In ThisDrawing.Layers
    If Mid(element.name, 1, 5) = "Atemp" Then
        element.name = Mid(element.name, 6)
    End If
    Next
End Sub

Private Sub CommandButton18_Click()
For a = 0 To ListBox1.ListCount - 1
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)

        CommandButton17_Click
        
    ThisDrawing.Save
    ThisDrawing.Close
Next


End Sub

Private Sub CommandButton19_Click()
For a = 0 To ListBox1.ListCount - 1
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)

    For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "T210-a1-att" Then
        
            attribs = element.GetAttributes
            Set attref = attribs(7)
            attref.TextString = "A2"
            
            Set attref = attribs(19)
            attref.TextString = "A2"
            Set attref = attribs(20)
            attref.TextString = "ENGLISH-CHINESE TRANSLATION."
            
            Set attref = attribs(4)
            attref.TextString = Mid(attref.TextString, 1, 17) + "A2.DWG"

            Set attref = attribs(39)
            attref.TextString = Mid(attref.TextString, 1, 21) + "/A2"
        End If
    Case Else
    End Select
    Next
    ThisDrawing.Save
    ThisDrawing.Close
Next


End Sub

Private Sub CommandButton2_Click()
ListBox1.RemoveItem ListBox1.ListIndex
End Sub

Private Sub CommandButton20_Click()
Dim pt(0 To 2) As Double
pt(0) = 0
pt(1) = 0
pt(2) = 0
For a = 0 To ListBox1.ListCount - 1
    DoEvents
   
    Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt, ListBox1.List(a), 1, 1, 1, 0)

    ThisDrawing.Save
Next
MsgBox "finish"
End Sub

Private Sub CommandButton21_Click()
For a = 0 To ListBox1.ListCount - 1
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)
'        ThisDrawing.Layers("60").Name = "61"
'        ThisDrawing.Layers("61").LayerOn = False
'        ThisDrawing.Layers.Add "60"
        Call insertBack
'        Call DwgRevDescription
    ThisDrawing.Save
    ThisDrawing.Close
Next
End Sub

Private Sub CommandButton22_Click()
For a = 0 To ListBox1.ListCount - 1
    DoEvents
    
    ThisDrawing.Application.Documents.Open ListBox1.List(a)
    blockName = "V" + Mid(ThisDrawing.name, 15, 3)

    ThisDrawing.SendCommand ("blockout" + vbCr + blockName + vbCr + blockName + vbCr)
    
    ThisDrawing.Close False
Next

End Sub

Private Sub CommandButton23_Click()
For a = 0 To ListBox1.ListCount - 1
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)

    For Each element In ThisDrawing.ModelSpace
    Select Case (element.EntityName)
    Case "AcDbText"
'        If element.TextString = "Dereck Shih" Then
'            element.TextString = "Leo Liao"
'        End If
'        If element.TextString = "Person A" Then
'            element.TextString = "Person B"
'        End If
'        If element.TextString = "F" Then
'            element.TextString = "G"
'        End If
'------------------------------------------------------------------------
    Case "AcDbBlockReference"
        If element.name = "Attributes & Code" Then
        
            attribs = element.GetAttributes
            Set attref = attribs(8)  'REV is the 8th attribute
            attref.TextString = "09"
            
        End If
'------------------------------------------------------------------------
'----------------CECI block (block.ceciDetail)-----------------------------------------------
        
        If element.name = AL_Name("block.ceciDetail") Then
              For Each ent In ThisDrawing.Blocks(AL_Name("block.ceciDetail"))
                    Select Case (ent.EntityName)
                    Case "AcDbText"
                    
                        If ent.TextString = "Leo Liao" Then
                            ent.TextString = "Dereck Shih"
                        End If
                        
                    Case Else
                    End Select
              Next
        End If
'----------------CECI block (block.ceciDetail)-----------------------------------------------

    Case Else
    End Select
    Next
    ThisDrawing.Save
    ThisDrawing.Close
Next

End Sub

Private Sub CommandButton24_Click()
'ROC 105.1.8 (2016-01-08): the as-built frames of the Xinyi line were wrong and all had to be replaced
    Dim pt(0 To 2) As Double
    pt(0) = 0
    pt(1) = 0
    pt(2) = 0
    
    For a = 0 To ListBox1.ListCount - 1
        DoEvents
        ThisDrawing.Application.Documents.Open ListBox1.List(a)
    
        Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt, AL_Dir("Blocks") & "R581_AsBuiltFrame.dwg", 1, 1, 1, 0)
        
        anObj.Delete
    
        ThisDrawing.Save
        ThisDrawing.Close
    Next

End Sub

Private Sub CommandButton25_Click()
    Dim Object As Object
        Dim PickedPoint As Variant
        Dim p1(0 To 1) As Double
        Dim Azimuth As Double
        Dim SN As Integer
        Dim PageNo As Integer
        Dim ARevNo As String
        Dim TotalPages As Integer
        Dim attribs As Variant
        
    DwgCheck.Hide
    On Error Resume Next
    
    ThisDrawing.Utility.GetEntity Object, PickedPoint, AL_T("prm.selectTheStartBlock")

    
    If Err <> 0 Then
        Exit Sub
    Else
        attribs = Object.GetAttributes
        SN = Val(attribs(7).TextString)
        ARevNo = attribs(8).TextString
    End If
    
Again:
        Set Object = Nothing
        ThisDrawing.Utility.GetEntity Object, PickedPoint, AL_T("prm.selectTheNextBlock")
        If Len(Object.name) = 0 Then Exit Sub
        SN = SN + 1
        attribs = Object.GetAttributes
        attribs(7).TextString = Format(SN, "000")
        attribs(8).TextString = ARevNo
GoTo Again

Unload Me
End Sub

Private Sub CommandButton26_Click()
    Dim Object1 As Object
    Dim Object2 As Object
    Dim pt As Variant
        Dim PickedPoint As Variant
        Dim p1(0 To 1) As Double
        Dim Azimuth As Double
        Dim SN As Integer
        Dim PageStr As String
        Dim PageNo As Integer
        Dim DwgNo As Integer
        Dim DwgStr As String
        Dim RevNo As String
        Dim ARevNo As String
        Dim ComputerDwgStr As String
        Dim TotalPages As Integer
        Dim attribs As Variant
        Dim attribsSrc1 As Variant
        Dim attribsSrc2 As Variant
        Dim a As Integer, b As Integer, c As Integer
    Me.Hide
'    On Error Resume Next
    On Error GoTo next1
    
    ThisDrawing.Utility.GetEntity Object1, PickedPoint, AL_T("prm.selectTheAnsaldoStartBlock")
next1:
    On Error GoTo next2
    ThisDrawing.Utility.GetEntity Object2, PickedPoint, AL_T("prm.selectTheSenyehStartBlock")
next2:
    
If Not Object1 Is Nothing Then
        attribsSrc1 = Object1.GetAttributes
        SN = Val(attribsSrc1(7).TextString)
        ARevNo = attribsSrc1(8).TextString
End If

If Object2 Is Nothing Then
    Unload Me
End If

        attribs = Object2.GetAttributes
        attribsSrc2 = Object2.GetAttributes
        DwgNo = Val(Right(attribs(0).TextString, 3))
        DwgStr = Left(attribs(0).TextString, Len(attribs(0).TextString) - 3)
        ComputerDwgStr = Left(attribs(8).TextString, Len(attribs(8).TextString) - 5)
        RevNo = attribs(1).TextString
        
        a = InStr(1, attribs(7).TextString, "T")
        b = InStr(1, attribs(7).TextString, "O")
        c = InStr(1, attribs(7).TextString, "F")
        PageNo = Val(Mid(attribs(7).TextString, a + 1, b - a - 1))
        TotalPages = Val(Right(attribs(7).TextString, Len(attribs(7).TextString) - c))
    
    For Each lyt In ThisDrawing.Layouts
        If lyt.name <> "Model" Then
            For Each AttCode In lyt.Block
                If AttCode.EntityName = "AcDbBlockReference" Then
                    If Not Object1 Is Nothing Then
                        If AttCode.name = Object1.name Then
                           attribs = AttCode.GetAttributes
                           cnt = UBound(attribsSrc1) - LBound(attribsSrc1)
                           For i = 0 To cnt
                                attribs(i).TextString = attribsSrc1(i).TextString
                           Next
                           attribs(7).TextString = Format(SN + lyt.TabOrder - 1, "000")
                           attribs(8).TextString = ARevNo
'                           SN = SN + 1
                        End If
                    End If
                    If AttCode.name = Object2.name Then
                        attribs = AttCode.GetAttributes
                        cnt = UBound(attribsSrc2) - LBound(attribsSrc2)
                        For i = 0 To cnt
                             attribs(i).TextString = attribsSrc2(i).TextString
                        Next
                        attribs(1).TextString = RevNo
                        attribs(0).TextString = DwgStr + Format(DwgNo + lyt.TabOrder - 1, "000")
                        attribs(4).TextString = AL_TO("out.pagePrefix") + str(PageNo + lyt.TabOrder - 1) + AL_TO("out.pageOf") + str(TotalPages) + AL_TO("out.pageSuffix")
                        attribs(7).TextString = "SHEET" + str(PageNo + lyt.TabOrder - 1) + " OF" + str(TotalPages)
                        attribs(8).TextString = ComputerDwgStr + Format(DwgNo + lyt.TabOrder - 1, "000") + "-" + RevNo
'                        PageNo = PageNo + 1
'                        DwgNo = DwgNo + 1
                    End If
                End If
            Next
        End If
    Next
Unload Me

End Sub

Private Sub CommandButton27_Click()
'Set xls = GetObject(, "Excel.Application")

    Dim Object1 As Object
    Dim Object2 As Object
    Dim pt As Variant
        Dim PickedPoint As Variant
        Dim p1(0 To 1) As Double
        Dim Azimuth As Double
        Dim SN As Integer
        Dim PageStr As String
        Dim PageNo As Integer
        Dim DwgNo As Integer
        Dim DwgStr As String
        Dim RevNo As String
        Dim ARevNo As String
        Dim ComputerDwgStr As String
        Dim TotalPages As Integer
        Dim attribs As Variant
        Dim a As Integer, b As Integer, c As Integer
    Me.Hide
'    On Error Resume Next
    On Error GoTo next1
    
    ThisDrawing.Utility.GetEntity Object1, PickedPoint, AL_T("prm.selectTheAnsaldoStartBlock")
next1:
    On Error GoTo next2
    ThisDrawing.Utility.GetEntity Object2, PickedPoint, AL_T("prm.selectTheSenyehStartBlock")
next2:
    
If Not Object1 Is Nothing Then
        attribs = Object1.GetAttributes
        SN = Val(attribs(7).TextString)
        ARevNo = attribs(8).TextString
End If

If Object2 Is Nothing Then
    Unload Me
End If

        attribs = Object2.GetAttributes
        DwgNo = Val(Right(attribs(0).TextString, 3))
        DwgStr = Left(attribs(0).TextString, Len(attribs(0).TextString) - 3)
        ComputerDwgStr = Left(attribs(8).TextString, Len(attribs(8).TextString) - 5)
        RevNo = attribs(1).TextString
        
        a = InStr(1, attribs(7).TextString, "T")
        b = InStr(1, attribs(7).TextString, "O")
        c = InStr(1, attribs(7).TextString, "F")
        PageNo = Val(Mid(attribs(7).TextString, a + 1, b - a - 1))
        TotalPages = Val(Right(attribs(7).TextString, Len(attribs(7).TextString) - c))

        
'        For Each lobj In ThisDrawing.Layouts
'            ThisDrawing.ActiveLayout = lobj
            If ThisDrawing.ActiveSpace = acModelSpace Then
                Set ASpace = ThisDrawing.ModelSpace
            Else
                Set ASpace = ThisDrawing.PaperSpace
            End If
            
            Dim ADim As Integer
            Dim SDim As Integer
            ADim = 0
            SDim = 0
            For Each AttCode In ASpace
                 If AttCode.EntityName = "AcDbBlockReference" Then
                     If AttCode.name = Object2.name Then
                        ADim = ADim + 1
                     End If
                 End If
            Next
            ReDim arObjPnts1(0 To ADim - 1, 0 To 2) As Variant
            ReDim arObjPnts2(0 To ADim - 1, 0 To 2) As Variant
            If Not Object1 Is Nothing Then
                ADim = 0
            End If
           For Each AttCode In ASpace
           If Not Object1 Is Nothing Then

                 If AttCode.EntityName = "AcDbBlockReference" Then
                     If AttCode.name = Object1.name Then
                        pt = AttCode.InsertionPoint
                        arObjPnts1(ADim, 0) = pt(0)
                        arObjPnts1(ADim, 1) = pt(1)
                        arObjPnts1(ADim, 2) = AttCode.Handle
                        ADim = ADim + 1
                     End If
                 End If
            End If
                 
                 If AttCode.EntityName = "AcDbBlockReference" Then
                     If AttCode.name = Object2.name Then
                        pt = AttCode.InsertionPoint
                        arObjPnts2(SDim, 0) = pt(0)
                        arObjPnts2(SDim, 1) = pt(1)
                        arObjPnts2(SDim, 2) = AttCode.Handle
                        SDim = SDim + 1
'                        xls.ActiveCell.Offset(0, 0).Value = pt(0)
'                        xls.ActiveCell.Offset(0, 1).Value = pt(1)
'                        xls.ActiveCell.Offset(0, 2).Value = "'" + AttCode.Handle
'                        xls.ActiveCell.Offset(1, 0).Activate
                     End If
                 End If
             Next
             
'            arObjPnts1 = SortArrayByCoords(arObjPnts1) 'sort by X first, then Y
'            arObjPnts2 = SortArrayByCoords(arObjPnts2) 'sort by X first, then Y
            
    Dim i As Integer
    Dim j As Integer
    Dim dblTmpVal1 As Variant
    Dim dblTmpVal2 As Variant
    Dim dblTmpVal3 As Variant
    If Not Object1 Is Nothing Then
    For i = UBound(arObjPnts1) To LBound(arObjPnts1) Step -1
     For j = LBound(arObjPnts1) + 1 To i
     '<-- Check for the X coordinates first and if they are equel -
     '<-- compare the the Y coordinates -->
         If ( _
                (arObjPnts1(j - 1, 1) < arObjPnts1(j, 1)) _
                Or ( _
                (arObjPnts1(j - 1, 1) = arObjPnts1(j, 1)) _
                And _
                (arObjPnts1(j - 1, 0) > arObjPnts1(j, 0)) _
                ) _
            ) Then
         dblTmpVal1 = arObjPnts1(j - 1, 0)
         dblTmpVal2 = arObjPnts1(j - 1, 1)
         dblTmpVal3 = arObjPnts1(j - 1, 2)
         arObjPnts1(j - 1, 0) = arObjPnts1(j, 0)
         arObjPnts1(j - 1, 1) = arObjPnts1(j, 1)
         arObjPnts1(j - 1, 2) = arObjPnts1(j, 2)
         arObjPnts1(j, 0) = dblTmpVal1
         arObjPnts1(j, 1) = dblTmpVal2
         arObjPnts1(j, 2) = dblTmpVal3
         End If
     Next j
     Next i
    End If
    For i = UBound(arObjPnts2) To LBound(arObjPnts2) Step -1
     For j = LBound(arObjPnts2) + 1 To i
     '<-- Check for the X coordinates first and if they are equel -
     '<-- compare the the Y coordinates -->
         If ( _
                (arObjPnts2(j - 1, 1) < arObjPnts2(j, 1)) _
                Or ( _
                (arObjPnts2(j - 1, 1) = arObjPnts2(j, 1)) _
                And _
                (arObjPnts2(j - 1, 0) > arObjPnts2(j, 0)) _
                ) _
            ) Then
         dblTmpVal1 = arObjPnts2(j - 1, 0)
         dblTmpVal2 = arObjPnts2(j - 1, 1)
         dblTmpVal3 = arObjPnts2(j - 1, 2)
         arObjPnts2(j - 1, 0) = arObjPnts2(j, 0)
         arObjPnts2(j - 1, 1) = arObjPnts2(j, 1)
         arObjPnts2(j - 1, 2) = arObjPnts2(j, 2)
         arObjPnts2(j, 0) = dblTmpVal1
         arObjPnts2(j, 1) = dblTmpVal2
         arObjPnts2(j, 2) = dblTmpVal3
         End If
     Next j
     Next i

            For i = 1 To ADim
            If Not Object1 Is Nothing Then

                   Set AttCode = ThisDrawing.HandleToObject(arObjPnts1(i - 1, 2))
                   attribs = AttCode.GetAttributes
                   attribs(7).TextString = Format(SN + i - 1, "000")
                   attribs(8).TextString = ARevNo
            End If
                   
                   Set AttCode = ThisDrawing.HandleToObject(arObjPnts2(i - 1, 2))
'                        xls.ActiveCell.Offset(0, 2).Value = "'" + arObjPnts2(i - 1, 2)
'                        xls.ActiveCell.Offset(1, 0).Activate
                   attribs = AttCode.GetAttributes
                   attribs(0).TextString = DwgStr + Format(DwgNo + i - 1, "000")
                   attribs(1).TextString = RevNo
                   attribs(4).TextString = AL_TO("out.pagePrefix") + str(PageNo + i - 1) + AL_TO("out.pageOf") + str(TotalPages) + AL_TO("out.pageSuffix")
                   attribs(7).TextString = "SHEET" + str(PageNo + i - 1) + " OF" + str(TotalPages)
                   attribs(8).TextString = ComputerDwgStr + Format(DwgNo + i - 1, "000") + "-" + RevNo
            Next
            

'        Next
    Unload Me
End Sub

Function SortArrayByCoords(ByVal arSource As Variant)
    Dim i As Integer
    Dim j As Integer
    Dim dblTmpVal As Variant
    For i = UBound(arSource) To LBound(arSource) Step -1
     For j = LBound(arSource) + 1 To i
     '<-- Check for the X coordinates first and if they are equel -
     '<-- compare the the Y coordinates -->
         If ( _
                (arSource(j - 1, 0) > arSource(j, 0)) _
                Or ( _
                (arSource(j - 1, 0) = arSource(j, 0)) _
                And _
                (arSource(j - 1, 1) < arSource(j, 1)) _
                ) _
            ) Then
         dblTmpVal(0) = arSource(j - 1, 0)
         dblTmpVal(1) = arSource(j - 1, 1)
         dblTmpVal(2) = arSource(j - 1, 2)
         arSource(j - 1, 0) = arSource(j, 0)
         arSource(j - 1, 1) = arSource(j, 1)
         arSource(j - 1, 2) = arSource(j, 2)
         arSource(j, 0) = dblTmpVal(0)
         arSource(j, 1) = dblTmpVal(1)
         arSource(j, 2) = dblTmpVal(2)
         End If
     Next j
     Next i
SortArrayByCoords = arSource
End Function

Private Sub CommandButton28_Click()
    For a = 0 To ListBox1.ListCount - 1
    tempstr = ""
        Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\result.txt") For Append As #2
            ListBox1.Selected(a) = True
            DoEvents
            ThisDrawing.Application.Documents.Open ListBox1.List(a)
            
            For Each Item In ThisDrawing.Blocks
                If Item.IsXRef Then
                 tempstr = tempstr + GetFilenameFromPath(Item.Path) + Chr(9)
                End If
            Next
            
                If tempstr = "" Then
                    Print #2, ThisDrawing.name + Chr(9) + "No Xref."
                Else
                    Print #2, ThisDrawing.name + Chr(9) + tempstr
                End If
                
            Set sset = Nothing
            ListBox1.Selected(a) = False
        Close #2
        ThisDrawing.Close False
    Next
Shell "notepad " + ProgramPath + "\AlignmentTools\Output\result.txt", vbNormalFocus
Kill AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\result.txt")
End Sub

Private Sub CommandButton29_Click()
Me.Hide
    Dim FirstLayoutName As String
    bFirst = True
    If ThisDrawing.Layouts.Count > 2 Then
        bFirst = False
        For Each lyt In ThisDrawing.Layouts
            If lyt.TabOrder = ThisDrawing.Layouts.Count - 1 Then FirstLayoutName = lyt.name
        Next
    End If
    For Each msview In ThisDrawing.Views
        If bFirst Then
            If ThisDrawing.Layouts.Item(1).name = "Model" Then
                ThisDrawing.Layouts.Item(0).name = msview.name
            Else
                ThisDrawing.Layouts.Item(1).name = msview.name
            End If
            bFirst = False
        Else
            ThisDrawing.SendCommand "_layout" & vbCr & "C" & vbCr & FirstLayoutName & vbCr & msview.name & vbCr
        End If
        FirstLayoutName = msview.name
        Set lyt = ThisDrawing.Layouts(msview.name)
       
        ' Make lyt created above the active layout
        ThisDrawing.ActiveLayout = lyt
        
        
        ' Before making a pViewport active the mspace property needs
        ' to be True for a floating viewport
        ThisDrawing.MSpace = True
        Dim retPt As Variant
        Dim centerPt(0 To 2) As Double
        
        retPt = ThisDrawing.Views.Item(msview.name).center
        centerPt(0) = retPt(0)
        centerPt(1) = retPt(1)
        centerPt(2) = 0
        ZoomCenter centerPt, ThisDrawing.Views.Item(msview.name).height
        
        ThisDrawing.Regen acActiveViewport
        ThisDrawing.MSpace = False
    Next
Unload Me
End Sub

Private Sub CommandButton3_Click()
ListBox1.Clear
End Sub

Private Sub CommandButton30_Click()
    For a = ThisDrawing.Layouts.Count - 1 To 0 Step -1
        If ThisDrawing.Layouts.Item(a).name <> "Model" And ThisDrawing.Layouts.Count > 2 Then
            ThisDrawing.Layouts.Item(a).Delete
        End If
    Next
End Sub

Private Sub CommandButton31_Click()
    Me.Hide
    Dim Object1 As Object

    On Error GoTo Finish
    
    ThisDrawing.Utility.GetEntity Object1, PickedPoint, AL_T("prm.selectAFrameBlock")
    SN = ThisDrawing.Utility.GetInteger(AL_T("prm.enterTheStartingViewNumber"))

    If ThisDrawing.ActiveSpace = acModelSpace Then
        Set ASpace = ThisDrawing.ModelSpace
    Else
        Set ASpace = ThisDrawing.PaperSpace
    End If

    ADim = 0
    For Each AttCode In ASpace
         If AttCode.EntityName = "AcDbBlockReference" Then
             If AttCode.name = Object1.name Then
                ADim = ADim + 1
             End If
         End If
    Next
    ReDim arObjPnts1(0 To ADim - 1, 0 To 2) As Variant
    ADim = 0
    For Each AttCode In ASpace
        If AttCode.EntityName = "AcDbBlockReference" Then
            If AttCode.name = Object1.name Then
               pt = AttCode.InsertionPoint
               arObjPnts1(ADim, 0) = pt(0)
               arObjPnts1(ADim, 1) = pt(1)
               arObjPnts1(ADim, 2) = AttCode.Handle
               ADim = ADim + 1
            End If
        End If
    Next
    
    Dim i As Integer
    Dim j As Integer
    Dim dblTmpVal1 As Variant
    Dim dblTmpVal2 As Variant
    Dim dblTmpVal3 As Variant
    
    For i = UBound(arObjPnts1) To LBound(arObjPnts1) Step -1
     For j = LBound(arObjPnts1) + 1 To i
     '<-- Check for the X coordinates first and if they are equel -
     '<-- compare the the Y coordinates -->
         If ( _
                (arObjPnts1(j - 1, 1) < arObjPnts1(j, 1)) _
                Or ( _
                (arObjPnts1(j - 1, 1) = arObjPnts1(j, 1)) _
                And _
                (arObjPnts1(j - 1, 0) > arObjPnts1(j, 0)) _
                ) _
            ) Then
         dblTmpVal1 = arObjPnts1(j - 1, 0)
         dblTmpVal2 = arObjPnts1(j - 1, 1)
         dblTmpVal3 = arObjPnts1(j - 1, 2)
         arObjPnts1(j - 1, 0) = arObjPnts1(j, 0)
         arObjPnts1(j - 1, 1) = arObjPnts1(j, 1)
         arObjPnts1(j - 1, 2) = arObjPnts1(j, 2)
         arObjPnts1(j, 0) = dblTmpVal1
         arObjPnts1(j, 1) = dblTmpVal2
         arObjPnts1(j, 2) = dblTmpVal3
         End If
     Next j
     Next i
    Dim insPoint As Variant
    Dim minExt As Variant
    Dim maxExt As Variant
    Dim centerPt(0 To 1) As Double
    For i = 1 To ADim
        Set AttCode = ThisDrawing.HandleToObject(arObjPnts1(i - 1, 2))
        insPoint = AttCode.InsertionPoint
        AttCode.GetBoundingBox minExt, maxExt
        centerPt(0) = (minExt(0) + maxExt(0)) / 2
        centerPt(1) = (minExt(1) + maxExt(1)) / 2
        Set anObj = ThisDrawing.Views.Add(Format(SN + i - 1, "000"))
        anObj.center = centerPt
        anObj.width = maxExt(0) - minExt(0)
        anObj.height = maxExt(1) - minExt(1)
        anObj.LayoutId = ThisDrawing.ActiveLayout.ObjectID
    Next
Finish:
Unload Me
End Sub

Private Sub CommandButton32_Click()
    Dim Object As Object
        Dim PickedPoint As Variant
        Dim p1(0 To 1) As Double
        Dim Azimuth As Double
        Dim SN As Integer
        Dim PageStr As String
        Dim PageNo As Integer
        Dim DwgNo As Integer
        Dim DwgStr As String
        Dim RevNo As String
        Dim ComputerDwgStr As String
        Dim TotalPages As Integer
        Dim attribs As Variant
        Dim a As Integer, b As Integer, c As Integer

    DwgCheck.Hide
    On Error Resume Next

    ThisDrawing.Utility.GetEntity Object, PickedPoint, AL_T("prm.selectTheStartBlock")


    If Err <> 0 Then
        Exit Sub
    Else
        attribs = Object.GetAttributes
        DwgNo = Val(Right(attribs(0).TextString, 3))
        DwgStr = Left(attribs(0).TextString, Len(attribs(0).TextString) - 3)
        ComputerDwgStr = Left(attribs(8).TextString, Len(attribs(8).TextString) - 5)
        RevNo = attribs(1).TextString

        a = InStr(1, attribs(7).TextString, "T")
        b = InStr(1, attribs(7).TextString, "O")
        c = InStr(1, attribs(7).TextString, "F")
        PageNo = Val(Mid(attribs(7).TextString, a + 1, b - a - 1))
        TotalPages = Val(Right(attribs(7).TextString, Len(attribs(7).TextString) - c))
    End If

Again:
        Set Object = Nothing
        ThisDrawing.Utility.GetEntity Object, PickedPoint, AL_T("prm.selectTheNextBlock")
        If Len(Object.name) = 0 Then Exit Sub
        PageNo = PageNo + 1
        DwgNo = DwgNo + 1
        attribs = Object.GetAttributes

        attribs(1).TextString = RevNo
        attribs(0).TextString = DwgStr + Format(DwgNo, "000")
        attribs(4).TextString = AL_TO("out.pagePrefix") + str(PageNo) + AL_TO("out.pageOf") + str(TotalPages) + AL_TO("out.pageSuffix")
        attribs(7).TextString = "SHEET" + str(PageNo) + " OF" + str(TotalPages)
        attribs(8).TextString = ComputerDwgStr + Format(DwgNo, "000") + "-" + RevNo
GoTo Again

Unload Me

End Sub

Private Sub CommandButton33_Click()
Me.Hide
            ThisDrawing.SendCommand "ltd" & vbCr
Unload Me
End Sub

Private Sub CommandButton34_Click()
Me.Hide
Dim ExcelObj As Object
Dim cmd As String
'Test If the Excel opened
If GetObject(, "Excel.Application") = "Microsoft Excel" Then
    Set ExcelObj = GetObject(, "Excel.Application")
    Do While ExcelObj.ActiveCell.Text <> ""   ' Run the loop.
        ThisDrawing.Application.Documents.Open ExcelObj.ActiveCell.Offset(0, 0).Value
        
        DoEvents
        If ExcelObj.ActiveCell.Offset(0, 1).Value <> "" Then
            cmd = ExcelObj.ActiveCell.Offset(0, 1).Value
        End If
        ThisDrawing.SendCommand cmd & vbCr
        If CheckBox1.Value = True Then ThisDrawing.Save
        ThisDrawing.Close False
        ExcelObj.ActiveCell.Offset(1, 0).Activate
    Loop
    Label3.Caption = AL_T("ui.aboutToOpen") & ExcelObj.ActiveCell.Text
Else
    MsgBox AL_T("msg.pleaseOpenTheFileProgram"), vbOKOnly
End If
Me.show
End Sub

Private Sub CommandButton35_Click()
'List all *.dwg files in folder TextBox2.Text
Dim ExcelObj As Object
'Test If the Excel opened
If GetObject(, "Excel.Application") = "Microsoft Excel" Then
    Set ExcelObj = GetObject(, "Excel.Application")
    Label3.Caption = AL_T("ui.aboutToOpen") & ExcelObj.ActiveCell.Text
    a = 0
    Myname = DirFirst(TextBox2.Text + TextBox3.Text + "*.dwg") ' Find the first subdirectory.
    Do While Myname <> ""   ' Run the loop.
        ' Skip the current and parent directories.
        If Myname <> "." And Myname <> ".." Then
            ' Use a bit comparison to make sure MyName is a directory.
                ExcelObj.ActiveCell.Offset(a, 0).Value = TextBox2.Text + Myname ' Display the directory name.
                'ExcelObj.ActiveCell.Offset(a, 0).Activate
                a = a + 1
        End If
        Myname = DirNext()    ' Find the next directory.
    Loop
    Label3.Caption = AL_T("ui.aboutToOpen") & ExcelObj.ActiveCell.Text
End If
End Sub

Private Sub CommandButton4_Click()
    Dim gpCode(0) As Integer
    Dim dataValue(0) As Variant
    gpCode(0) = 8
    dataValue(0) = "0"
For a = 0 To ListBox1.ListCount - 1
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\result.txt") For Append As #1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)
    
'Check layer 0
        
        tempstr = ""
        Set sset = ThisDrawing.SelectionSets.Add("Layer0")
        sset.Select acSelectionSetAll, , , gpCode, dataValue
        If sset.Count = 1 Then
        If sset.Item(0).EntityName = "AcDbViewport" Then
        Else
         tempstr = tempstr + AL_T("txt.layer0ContainsEntities") + Format(sset.Count, "0") + Chr(9)
        End If
        Else
        If sset.Count > 1 Then
         tempstr = tempstr + AL_T("txt.layer0ContainsEntities") + Format(sset.Count, "0") + Chr(9)
        End If
        End If
        
        
'Check layer names
    For Each Item In ThisDrawing.Layers
        If Not IsNumeric(Item.name) Then
         tempstr = tempstr + AL_T("txt.layerName") + Item.name + AL_T("txt.isNotNumeric") + Chr(13) + Chr(10)
        End If
        
            Select Case (Item.color)
            Case 0, 1, 2, 3, 4, 5, 11, 7, 251, 252, 253, 254, 255, 256
            Case Else
                tempstr = tempstr + AL_T("txt.color") + Format(Item.color, "0") + AL_T("txt.isNotAllowedLayerName") + Item.name + ")" + Chr(13) + Chr(10)
            End Select
'            If Item.color = 9 Then Item.color = 251
            
    Next
    
'Check inside blocks
    For Each Item In ThisDrawing.Blocks
        For Each elem In Item
            Select Case (elem.color)
            Case 0, 1, 2, 3, 4, 5, 11, 7, 251, 252, 253, 254, 255, 256
            Case Else
                tempstr = tempstr + AL_T("txt.colorInBlock") + Format(elem.color, "0") + AL_T("txt.isNotAllowed") + Item.name + "/" + elem.EntityName + Chr(13) + Chr(10)
            End Select
            
            Select Case UCase(elem.Linetype)
            Case "CONTINUOUS", "DASHED", "DASHEDX2", "DASHDOT", "HIDDEN", "DIVIDE", "CENTER", "BYLAYER", "BYBLOCK", "DOT"
            Case Else
                tempstr = tempstr + AL_T("txt.linetypeInBlock") + elem.Linetype + AL_T("txt.isNotAllowed") + Item.name + "/" + elem.EntityName + Chr(13) + Chr(10)
            End Select
'            If elem.Linetype = "dot" Then elem.Linetype = "DIVIDE"
            
'            If elem.color = 92 Then elem.color = 4
'            If elem.color = 220 Then elem.color = 1
'            If elem.color = 6 Then elem.color = 4
        Next
    Next
    
    
'Check linetypes
    For Each Item In ThisDrawing.Linetypes
        Select Case UCase(Item.name)
        Case "CONTINUOUS", "DOT", "DASHED", "DASHEDX2", "DASHDOT", "HIDDEN", "DIVIDE", "CENTER", "BYLAYER", "BYBLOCK"
        Case Else
         tempstr = tempstr + AL_T("txt.linetype") + Item.name + AL_T("txt.isNotAllowed2") + Chr(9)
        End Select
    Next
    
'Check fonts
    For Each Item In ThisDrawing.TextStyles
        Select Case UCase(Item.BigFontFile)
        Case "DAYUMP.SHX", ""
        Case Else
         tempstr = tempstr + AL_T("txt.font") + Item.BigFontFile + AL_T("txt.isNotAllowed2") + Chr(9)
        End Select
    Next
    For Each Item In ThisDrawing.TextStyles
        Select Case UCase(Item.fontFile)
        Case "ARIAL.TTF", "ROMANS.SHX", "THROMANS.SHX", "ROMANS"
        Case Else
         tempstr = tempstr + AL_T("txt.font") + Item.fontFile + AL_T("txt.isNotAllowed2") + Chr(9)
        End Select
    Next
    
'Check text width factors inside blocks
'    For Each obj In ThisDrawing.Blocks
'        For Each Item In obj
'            Select Case (Item.ObjectName)
'            Case "AcDbText"
'                If Item.ScaleFactor <> 0.75 Then
'                    tempstr = tempstr + "Text width factor in block (" + Format(Item.ScaleFactor, "0.00") + ") is not allowed" + Item.EntityName + Chr(13) + Chr(10)
'                End If
'            Case Else
'            End Select
'        Next
'    Next

'Check whether the color and linetype of entities are BYLAYER
    For Each Item In ThisDrawing.ModelSpace
            Select Case (Item.color)
            Case 0, 1, 2, 3, 4, 5, 7, 11, 251, 252, 253, 254, 255, 256
            Case Else
                tempstr = tempstr + AL_T("txt.color") + Format(Item.color, "0") + AL_T("txt.isNotAllowed2") + Chr(9)
            End Select
            
            Select Case (Item.EntityName)
            Case "AcDbText"
'                If Item.ScaleFactor <> 0.75 Then
'                 tempstr = tempstr + "ModelSpace width factor (" + Format(Item.ScaleFactor, "0.00") + ") is not allowed" + Item.EntityName + Chr(13) + Chr(10)
'               End If
            Case Else
            End Select
            
            Select Case (Item.Linetype)
            Case "BYLAYER"
                tempstr = tempstr + AL_T("txt.linetype") + Item.Linetype + AL_T("txt.isNotAllowed2") + Chr(9)
            End Select
    Next
    For Each Item In ThisDrawing.PaperSpace
        Select Case (Item.EntityName)
        Case "AcDbViewport"
        Case Else
            Select Case (Item.color)
            Case 0, 1, 2, 3, 4, 5, 7, 11, 251, 252, 253, 254, 255, 256
            Case Else
                tempstr = tempstr + AL_T("txt.color") + Format(Item.color, "0") + AL_T("txt.isNotAllowed2") + Chr(9)
            End Select
            
            Select Case (Item.EntityName)
            Case "AcDbText"
'                If Item.ScaleFactor <> 0.75 Then
'                 tempstr = tempstr + "PaperSpace width factor (" + Format(Item.ScaleFactor, "0.00") + ") is not allowed" + Item.EntityName + Chr(13) + Chr(10)
'               End If
            Case Else
            End Select
            
            Select Case (Item.Linetype)
            Case "BYLAYER"
                tempstr = tempstr + AL_T("txt.linetype") + Item.Linetype + AL_T("txt.isNotAllowed2") + Chr(9)
            End Select
        End Select
    Next
    
'Output the result
        If tempstr = "" Then
            Print #1, ThisDrawing.name + Chr(9) + "Ok."
        Else
            Print #1, ThisDrawing.name + Chr(9) + tempstr
        End If
        
    Set sset = Nothing
    ListBox1.Selected(a) = False
Close #1
    ThisDrawing.Close False
Next
Shell "notepad " + ProgramPath + "\AlignmentTools\Output\result.txt", vbNormalFocus
'Kill ProgramPath + "\AlignmentTools\Output\result.txt"
End Sub

Private Sub CommandButton5_Click()
    Dim gpCode(0) As Integer
    Dim dataValue(0) As Variant
    gpCode(0) = 8
    dataValue(0) = "0"
For a = 0 To ListBox1.ListCount - 1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.Open ListBox1.List(a)
    
'Check layer 0
        
        Set sset = ThisDrawing.SelectionSets.Add("Layer0")
        sset.Select acSelectionSetAll, , , gpCode, dataValue
        For Each element In sset
        Select Case (element.EntityName)
        Case "AcDbViewport"
        Case Else
            element.Erase
        End Select
        Next
    ListBox1.Selected(a) = False
    ThisDrawing.Save
        Set sset = Nothing
Next
End Sub

Private Sub CommandButton6_Click()
    Dim fgpCode(0 To 9) As Integer
    Dim fdataValue(0 To 9) As Variant
    fgpCode(0) = -4
    fgpCode(1) = 6
    fgpCode(2) = 62
    fgpCode(3) = -4
    fgpCode(4) = -4
    fgpCode(5) = -4
    fgpCode(6) = 0
    fgpCode(7) = 69
    fgpCode(8) = -4
    fgpCode(9) = -4
    fdataValue(0) = "<OR"
    fdataValue(1) = "BYLAYER"
    fdataValue(2) = 256
    fdataValue(3) = "OR>"
    fdataValue(4) = "<NOT"
    fdataValue(5) = "<AND"
    fdataValue(6) = "VIEWPORT"
    fdataValue(7) = 1
    fdataValue(8) = "AND>"
    fdataValue(9) = "NOT>"
    
'Fixbylayer
For a = 0 To ListBox1.ListCount - 1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)
        
        Set sset = ThisDrawing.SelectionSets.Add("Layer0")
        sset.Select acSelectionSetAll, , , fgpCode, fdataValue
        For Each element In sset
            element.color = ThisDrawing.Layers.Item(element.Layer).color
            element.Linetype = ThisDrawing.Layers.Item(element.Layer).Linetype
        Next
        Set sset = Nothing
    ListBox1.Selected(a) = False
    ThisDrawing.Save
Next
End Sub

Private Sub CommandButton7_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
For a = 0 To ListBox1.ListCount - 1
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\co.txt") For Append As #1
    ListBox1.Selected(a) = True
    DoEvents
    ThisDrawing.Open ListBox1.List(a)
    
    For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "FRAME_BUB_A1_A4" Then
        
            attribs = element.GetAttributes
           tempstr = ""
           tempstr = tempstr + ListBox1.List(a) + Chr(9)
            Set attref = attribs(4)
           tempstr = tempstr + attref.TextString + Chr(9)
            Set attref = attribs(5)
           tempstr = tempstr + attref.TextString + Chr(9)
            Set attref = attribs(6)
           tempstr = tempstr + attref.TextString + Chr(9)
            Set attref = attribs(19)
           tempstr = tempstr + attref.TextString + Chr(9)
            Print #1, tempstr
        End If
    Case Else
    End Select
    Next

    ListBox1.Selected(a) = False
Close #1
Next
Shell "notepad " + ProgramPath + "\AlignmentTools\Output\co.txt", vbNormalFocus
End Sub

Private Sub CommandButton8_Click()
Open AL_ANSIPath(ProgramPath + "\dwglist.txt") For Input As #1
    Do
        Line Input #1, tempstr
        ListBox1.AddItem tempstr
    Loop Until EOF(1)
Close #1
End Sub

Private Sub CommandButton9_Click()
Dim num1 As Byte, num2 As Byte
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\result.txt") For Output As #2
For a = 0 To ListBox1.ListCount - 1
FileNumber = FreeFile
Open AL_ANSIPath(ListBox1.List(a)) For Binary Access Read As FileNumber
    Get #1, 5, num1
    Get #1, 6, num2
    Verstr = Chr(num1) + Chr(num2)
    Select Case (Verstr)
    Case "14"
        verstring = "AutoCAD R14"
    Case "15"
        verstring = "AutoCAD 2000"
    Case Else
        verstring = "Code " + Format(num1, "0 ") + Format(num2, "0")
    Print #2, ListBox1.List(a) + Chr(9) + verstring
    End Select
Close FileNumber
Next
Close #2
Shell "notepad " + ProgramPath + "\AlignmentTools\Output\result.txt", vbNormalFocus
'Kill  ProgramPath+"\AlignmentTools\Output\result.txt"
End Sub

Private Sub Frame1_Click()

End Sub

Private Sub ListBox1_Click()

End Sub

Private Sub TextBox1_Change()

End Sub

Private Sub TextBox3_Change()
    CommandButton35.ControlTipText = AL_T("ui.list") + TextBox3.Text + "*.dwg"
End Sub

Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
'Open "C:\Program Files\AutoCAD 2007\acad2007.cfg" For Input As #1
'Do
'    Line Input #1, tempstr
'    If Mid(tempstr, 1, 9) = "PlotterId" Then
'        ComboBox1.AddItem Mid(tempstr, 11)
'    End If
'Loop Until EOF(1)
'Close
Dim fso
Set fso = CreateObject("Scripting.FileSystemObject")
If (fso.FileExists(ProgramPath + "\ini\printdwg.ini")) Then

    Open AL_ANSIPath(ProgramPath + "\AlignmentTools\ini\printdwg.ini") For Input As #1
    Line Input #1, tempstr
    TextBox1.Text = tempstr
    Line Input #1, tempstr
    ComboBox1.Text = tempstr
    Close #1
End If

'Modofy machine initialized
    On Error GoTo openExcelMSG
    Dim ExcelObj As Object
    'Test If the Excel opened
    If GetObject(, "Excel.Application") = "Microsoft Excel" Then
        Set ExcelObj = GetObject(, "Excel.Application")
        Label3.Caption = AL_T("ui.aboutToOpen") & ExcelObj.ActiveCell.Text
    Else
        MsgBox AL_T("msg.pleaseOpenTheFileProgram"), vbOKOnly
    End If
    
    CommandButton35.ControlTipText = AL_T("ui.list") + TextBox3.Text + "*.dwg"

TextBox2.Text = GetSetting(appName:="AlignmentTools", Section:="ModifyMachine", key:="Folder", Default:=AL_WorkDir() & "\")
CheckBox1.Value = GetSetting(appName:="AlignmentTools", Section:="ModifyMachine", key:="bSave", Default:="True")
TextBox3.Text = GetSetting(appName:="AlignmentTools", Section:="ModifyMachine", key:="Prefix", Default:="NSCR")

openExcelMSG:
    If Err = 429 Then
        MsgBox AL_T("msg.pleaseOpenTheFileProgram"), vbOKOnly
        Me.Hide
    End If
    
End Sub

Private Sub UserForm_Terminate()
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\ini\printdwg.ini") For Output As #1
Print #1, TextBox1.Text
Print #1, ComboBox1.Text
Close #1

SaveSetting "AlignmentTools", "ModifyMachine", "Folder", TextBox2.Text
SaveSetting "AlignmentTools", "ModifyMachine", "bSave", CheckBox1.Value
SaveSetting "AlignmentTools", "ModifyMachine", "Prefix", TextBox3.Text

End Sub

Private Sub CommandButton14_Click()
For a = 0 To ListBox1.ListCount - 1
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)

    For Each element In ThisDrawing.PaperSpace
    Select Case (element.EntityName)
    Case "AcDbBlockReference"
        If element.name = "DWGFRAME" Then
        
            attribs = element.GetAttributes
            Set attref = attribs(9)
            attref.StyleName = "DAYUMP"
        End If
    Case Else
    End Select
    Next
    ThisDrawing.Save
    ThisDrawing.Close
Next

End Sub

Private Sub CommandButton15_Click()
For a = 0 To ListBox1.ListCount - 1
    DoEvents
    ThisDrawing.Application.Documents.Open ListBox1.List(a)

    For Each element In ThisDrawing.Blocks
    Select Case (element.name)
    Case "DWGFRAME"
            For Each anObj In element
                If anObj.color = 6 Then
                    anObj.color = acRed
                End If
            Next
    Case Else
    End Select
    Next
    ThisDrawing.Save
    ThisDrawing.Close
Next

End Sub

Private Sub CommandButton16_Click()
    Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\layername.txt") For Output As #1
    For Each element In ThisDrawing.Layers
        Print #1, element.name
    Next
    Close #1
End Sub
