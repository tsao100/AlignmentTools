Sub SyncNow()
Set xls = GetObject(, "Excel.Application")
For Each elem In ThisDrawing.ModelSpace
    If elem.EntityName = "AcDbText" Then
        xls.ActiveCell.Offset(0, 0).Value = "'" + elem.Handle
        xls.ActiveCell.Offset(0, 1).Value = elem.TextString
        xls.ActiveCell.Offset(1, 0).Activate
    End If
Next

ThisDrawing.Regen (1)
End Sub


Sub MakeTrack2VAL()
Set Obj = ThisDrawing.HandleToObject("1b1")
Obj.TextString = "Success"
End Sub


Sub getlinedata()
Dim EndPoint As Variant
Set xls = GetObject(, "Excel.Application")
For Each elem In ThisDrawing.ModelSpace
    If elem.EntityName = "AcDbLine" Then
        xls.ActiveCell.Offset(0, 0).Value = "'" + elem.Handle
        EndPoint = elem.EndPoint
        xls.ActiveCell.Offset(0, 1).Value = EndPoint(1)
        xls.ActiveCell.Offset(1, 0).Activate
    End If
Next

End Sub
