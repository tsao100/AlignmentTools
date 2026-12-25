'Public inCommands As Boolean
'Public LastObjectsModified As Collection

Private Sub AcadDocument_Activate()
'    MsgBox ProgramPath
    Call References_RemoveMissing
    
    Call UpdateALDPro
    
    Call ExecuteBatchFile
End Sub

'Private Sub AcadDocument_BeginCommand(ByVal CommandName As String)
'    a = 1
'End Sub

'Private Sub AcadDocument_EndCommand(ByVal CommandName As String)
'    If LastObjectsModified.Count = 0 Then Exit Sub
'    If inCommands Then Exit Sub Else inCommands = True
'    Dim mObject As AcadEntity
'
'        For Each mObject In LastObjectsModified
'            Select Case mObject.EntityName
'            Case "AcDbBlockReference"
'
'                mObject.Rotation = 0
'            End Select
'        Next mObject
'
'    Set LastObjectsModified = New Collection
'    inCommands = False

'End Sub

'Private Sub AcadDocument_ObjectAdded(ByVal Obj As Object)
'    On Error GoTo Pexit
'
'    SaveSetting "AlignmentTools", "ProControl", "bAddObject", True
'
'    Dim StartPoint As Variant
'    Dim EndPoint As Variant
'    Set xls = GetObject(, "Excel.Application")
'    On Error GoTo Pexit
'
'        If Obj.EntityName = "AcDbLine" Then
'
'            StartPoint = Obj.StartPoint
'            EndPoint = Obj.EndPoint
'            xls.ActiveCell.Offset(0, 0).Value = StartPoint(0)
'            xls.ActiveCell.Offset(0, 1).Value = StartPoint(1)
'            xls.ActiveCell.Offset(0, 2).Value = EndPoint(0)
'            xls.ActiveCell.Offset(0, 3).Value = EndPoint(1)
'            xls.ActiveCell.Offset(0, 4).Value = "'" & Obj.Handle
'            xls.ActiveCell.Offset(1, 0).Activate
'        End If
'    SaveSetting "AlignmentTools", "ProControl", "bAddObject", False
'
'Pexit:
'
'End Sub

'
'
'Private Sub AcadDocument_EndCommand(ByVal CommandName As String)
'    Utility.Prompt (vbCr + CommandName + " executed.")
'
'End Sub

'Private Sub AcadDocument_ObjectModified(ByVal Obj As Object)
'    If inCommands Then Exit Sub Else inCommands = True
'
'    Dim mObject As AcadEntity
'
'    On Error GoTo ExitMe
''    Set mObject = Obj
'    LastObjectsModified.Add Obj
'
'ExitMe:
'    inCommands = False

'Dim EndPoint As Variant
'Set xls = GetObject(, "Excel.Application")
'
'On Error GoTo Pexit
'    Dim point As Variant
'    Debug.Print obj.Handle
'    If obj.EntityName = "AcDbLine" Then
'        xls.Sheets("Sheet1").Range("C1").Value = "Line"
'        point = obj.EndPoint
'        Debug.Print point(1)
'
'        Dim xdataOut As Variant
'        Dim xtypeOut As Variant
'        obj.GetXData "", xtypeOut, xdataOut
'        EndPoint = obj.EndPoint
'        xls.Sheets(xdataOut(1)).Range(xdataOut(2)).Value = EndPoint(1)
''    xls.Sheets("Sheet2").Range("C1").Value = ""
'    End If
'
'Pexit:
'End Sub


'Private Sub AcadDocument_ObjectAdded(ByVal Object As Object)
''    Utility.Prompt (vbCr + Object.ObjectName + " added.")
'    Utility.Prompt (vbCr + Format(Object.Radius, "000"))
'End Sub


'Private Sub AcadDocument_ObjectErased(ByVal objectID As Long)
'    Dim xdataType As Variant
'    Dim xdataValue As Variant
'    Set ThisObj = ThisDrawing.ObjectIdToObject32(objectID)
'    On Error GoTo No_XData
'    ThisObj.GetXData "", xdataType, xdataValue
'    PrevHandle = xdataValue(4)
'    NextHandle = xdataValue(5)
'    If PrevHandle <> "" Then
'        Set PrevObj = ThisDrawing.HandleToObject(PrevHandle)
'        PrevObj.GetXData "", xdataType, xdataValue
'        xdataValue(5) = NextHandle
'        PrevObj.SetXData xdataType, xdataValue
'    End If
'    If NextHandle <> "" Then
'        Set NextObj = ThisDrawing.HandleToObject(NextHandle)
'        NextObj.GetXData "", xdataType, xdataValue
'        xdataValue(4) = PrevHandle
'        NextObj.SetXData xdataType, xdataValue
'    End If
'
'No_XData:
'    a = Err
'    b = 1
'    ThisDrawing.SendCommand "REDO 1 "
'End Sub

'Private Sub AcadDocument_SelectionChanged()
'
'    Dim xdataType As Variant
'    Dim xdataValue As Variant
'    Dim ExcelObj As Excel.Application
'    'Test If the Excel opened
'    On Error GoTo EXCEL_Not_Open
'        If GetObject(, "Excel.Application") = "Microsoft Excel" Then
'            Set ExcelObj = GetObject(, "Excel.Application")
'        End If
'
'                SaveSetting "AlignmentTools", "ChainageMark", "UpdateEnabled", 0
'    If PickfirstSelectionSet.Count >= 1 Then
'            If Err <> 429 Then
'                ExcelObj.Cells(1, 1).Activate
'                PickfirstSelectionSet.Item(0).GetXData "", xdataType, xdataValue
'                ThisHande = PickfirstSelectionSet.Item(0).Handle
'                Do
'                    Set FirstObj = ThisDrawing.HandleToObject(ThisHande)
'                    FirstObj.GetXData "", xdataType, xdataValue
'                    ThisHande = xdataValue(4)
'                Loop Until xdataValue(4) = ""
'                Do
'                ExcelObj.ActiveCell.Offset(0, 0).Value = FirstObj.name
'                ExcelObj.ActiveCell.Offset(0, 1).Value = xdataValue(1)
'                ExcelObj.ActiveCell.Offset(0, 2).Value = xdataValue(2)
'                ExcelObj.ActiveCell.Offset(0, 3).Value = xdataValue(3)
'                ExcelObj.ActiveCell.Offset(0, 100).Value = FirstObj.Handle
'                ExcelObj.ActiveCell.Offset(0, 101).Value = xdataValue(4)
'                ExcelObj.ActiveCell.Offset(0, 102).Value = xdataValue(5)
'                If xdataValue(4) <> "" Then
'                    ExcelObj.ActiveCell.Offset(-1, 4).Value = ExcelObj.ActiveCell.Offset(0, 3).Value - ExcelObj.ActiveCell.Offset(-1, 3).Value
'                    ExcelObj.ActiveCell.Offset(0, 3).Formula = "=" & ExcelObj.ActiveCell.Offset(-1, 3).Address & "+" & ExcelObj.ActiveCell.Offset(-1, 4).Address
'                End If
'                ExcelObj.ActiveCell.Offset(1, 0).Activate
'                If xdataValue(5) = "" Then Exit Do
'                Set FirstObj = ThisDrawing.HandleToObject(xdataValue(5))
'                FirstObj.GetXData "", xdataType, xdataValue
'                Loop
'            End If
'    Else
'            ExcelObj.Cells.Clear
'    End If
'                SaveSetting "AlignmentTools", "ChainageMark", "UpdateEnabled", 1
'
'    Exit Sub
'
'EXCEL_Not_Open:
''    MsgBox "Excel not Ready, please make it ready and try again"
'End Sub
