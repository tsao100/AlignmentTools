 
Sub References_RemoveMissing()
     'Macro purpose:  To remove missing references from the VBE
     
    Dim theRef As Variant, i As Long
     
    On Error Resume Next
    
    Set objVB = ThisDrawing.Application.VBE
    Set objRef = objVB.ActiveVBProject.References
    
    For i = objRef.Count To 1 Step -1
        Set theRef = objRef.Item(i)
        If theRef.isbroken = True Then
            objRef.Remove theRef
        End If
    Next i
     
    If Err <> 0 Then
        MsgBox "A missing reference has been encountered!" _
        & "You will need to remove the reference manually.", _
        vbCritical, "Unable To Remove Missing Reference"
    End If
     
    On Error GoTo 0
End Sub
