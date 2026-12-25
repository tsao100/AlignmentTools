Sub ExportToKML()

    Dim objEnt As AcadEntity
    Dim objMS As AcadModelSpace
    Dim objPt As Variant
    Dim strKML As String
    Dim strFileName As String
    Dim intFileNum As Integer
    
    ' Get a reference to the active ModelSpace
    Set objMS = ThisDrawing.ModelSpace
    
    ' Set up the KML file header
    strKML = "<?xml version='1.0' encoding='UTF-8'?>" & vbCrLf
    strKML = strKML & "<kml xmlns='http://earth.google.com/kml/2.0'>" & vbCrLf
    strKML = strKML & "<Document>" & vbCrLf
    
    ' Loop through all entities in the ModelSpace
    For Each objEnt In objMS
        ' Check if the entity has a coordinate property
        If Not objEnt.Coordinate(0) Is Nothing Then
            ' Get the entity's coordinates and convert them to WGS84
            objPt = objEnt.Coordinate(0)
            objPt = ConvertUTMToWGS84(objPt(0), objPt(1))
            
            ' Add the entity's coordinates to the KML file
            strKML = strKML & "<Placemark>" & vbCrLf
            strKML = strKML & "<name>" & objEnt.ObjectName & "</name>" & vbCrLf
            strKML = strKML & "<Point>" & vbCrLf
            strKML = strKML & "<coordinates>" & objPt(1) & "," & objPt(0) & "</coordinates>" & vbCrLf
            strKML = strKML & "</Point>" & vbCrLf
            strKML = strKML & "</Placemark>" & vbCrLf
        End If
    Next
    
    ' Set up the KML file footer
    strKML = strKML & "</Document>" & vbCrLf
    strKML = strKML & "</kml>"
    
    ' Prompt the user for a file name to save the KML file as
    strFileName = InputBox("Enter a file name to save the KML file as:")
    If strFileName <> "" Then
        ' Open a file for writing
        intFileNum = FreeFile()
        Open AL_ANSIPath(strFileName) For Output As #intFileNum
        
        ' Write the KML file contents to the file
        Print #intFileNum, strKML
        
        ' Close the file
        Close #intFileNum
        
        ' Notify the user that the file was saved successfully
        MsgBox "KML file saved successfully as " & strFileName
    End If
    
End Sub
