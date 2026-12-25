Sub findintpt()
    '(command "-vbarun" "findintpt")
    ' Find the intersection, draw a circle on it and write its coordinates to co.txt
    ' to select entities to add.
    
    ' Create the selection set
'    Dim ssetObj As AcadSelectionSet


    Dim pt(0 To 2) As Double
    On Error GoTo continue
        ThisDrawing.SelectionSets.Item("TEST_SSET").Delete
continue:
        Set ssetObj = ThisDrawing.SelectionSets.Add("TEST_SSET")
    
    ' Add entities to a selection set by prompting user to select on the screen
    ssetObj.SelectOnScreen
    objq = 1
    Kill AL_ANSIPath(AL_Root() & "\Output\co.txt")
 Open AL_ANSIPath(AL_Root() & "\Output\co.txt") For Output As #1
   
    For Each elem In ssetObj
    
        If objq = 1 Then
            Set lineObj = elem
            objq = 2
        Else
        ' Find the intersection points between the line and the circle
        Dim intPoints As Variant
        intPoints = lineObj.IntersectWith(elem, acExtendNone)
    
        ' Print all the intersection points
        Dim i As Integer, j As Integer, k As Integer
        Dim str As String
        j = 0
        k = 0
            If VarType(intPoints) <> vbEmpty Then
                For i = LBound(intPoints) To UBound(intPoints)
                
                    
                    pt(0) = intPoints(j)
                    pt(1) = intPoints(j + 1)
                    pt(2) = intPoints(j + 2)
                    
                    Print #1, Format(pt(0), "0.00000") & " " & Format(pt(1), "0.00000")
              
                    Set anObj = ThisDrawing.ModelSpace.AddCircle(pt, 0.0065)
                    anObj.color = acRed
                    
                    i = i + 2
                    j = j + 3
                    k = k + 1
                Next
            End If
        End If
    Next
    
Close #1

Dim fso As Object
Dim sfile As String
Set fso = CreateObject("shell.application")
sfile = AL_Root() & "\Output\co.txt"
fso.Open (sfile)
    

ssetObj.Delete
End Sub
    
Public Function GetFilenameFromPath(ByVal strPath As String) As String
' Returns the rightmost characters of a string upto but not including the rightmost '\'
' e.g. 'c:\winnt\win.ini' returns 'win.ini'

    If Right$(strPath, 1) <> "\" And Len(strPath) > 0 Then
        GetFilenameFromPath = GetFilenameFromPath(Left$(strPath, Len(strPath) - 1)) + Right$(strPath, 1)
    End If
End Function

Public Function AddPreFix(str)
    a = str
    Do While Len(a) < 4
     a = "0" + a
    Loop
    AddPreFix = a
End Function

Sub ChangeColorSerial()
    Set sset = ThisDrawing.SelectionSets.Add("TrackCL")
    sset.SelectOnScreen
    a = 1
For Each element In sset
    element.color = (a Mod 7) + 1
    a = a + 1
Next
    sset.Delete
End Sub


Sub DelSS(name)
 For Each ss In ThisDrawing.SelectionSets
    If ss.name = name Then
        ss.Delete
    End If
 Next
End Sub
