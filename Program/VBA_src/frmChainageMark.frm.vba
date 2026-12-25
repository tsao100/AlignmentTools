'Version 1.02: changed the byte length of chainage from Chainage As String * 10 to Chainage As String * 15
'Version 1.03: integrated the track-name function
'Private Type Coordinates
'    Easting As String * 12
'    Northing As String * 13
'End Type
'
'Private Type AlignmentData
'    Plat As String * 3
'    UpDown As String * 1
'    TSC As String * 2
'    NE As Coordinates
'    Chainage As String * 15
'    Azimuth As String * 13
'    length As String * 15
'    RadiusCurveType As String * 8
'    CircularCurveNo As String * 9
'End Type

Private Type TrackName
    index As String * 4
    Name1 As String * 10
    Name2 As String * 13
    Name3 As String * 50
    Name4 As String * 50
End Type

Dim Ha(0 To 500) As AlignmentData
Dim HB(0 To 500) As AlignmentData

Dim mypath, Myname
Dim HAQuantity As Integer       'Number of horizontal alignment records
Dim HBQuantity As Integer       'Number of horizontal alignment records; arcs longer than a half circle are split in two for the inverse chainage/offset calculation.
Dim VA(700) As VerticalAlignment
Dim VAQuantity As Integer       'Number of vertical alignment records

Dim CurrentIndex As Integer
Dim UnknowChainage As Double
Dim UnknowOffset As Double
Dim OriginPoint(0 To 2) As Double
Dim pt1(0 To 2) As Double
Dim pt2(0 To 2) As Double
Dim pt3(0 To 2) As Double
Dim Pt4(0 To 2) As Double
Dim zcenter(0 To 2) As Double
Dim anObj As Object
Dim anobj1 As Object
Dim anobj2 As Object
Dim anobj3 As Object
Dim stylec As Integer
Dim styled As Integer
Dim insertionPnt(0 To 2) As Double
Dim tn As TrackName
Dim w1 As Long, w2 As Long, w3 As Long, w4 As Long, fp As Long
Dim continuemode As Boolean
Dim RuleArray(), ruleItemQuantity
Dim PreDistance As Double


Private Sub BtnSpacingRuleEditor_Click()
    Dim ExcelObj As Object
    'Test If the Excel opened
    On Error GoTo EXCEL_Not_Open
        If GetObject(, "Excel.Application") = "Microsoft Excel" Then
            Set ExcelObj = GetObject(, "Excel.Application")
        End If
        If ExcelObj.ActiveWorkbook.name = "BasePlateSpacingRules.xlsm" Then
            ExcelObj.Application.Windows(1).Activate
            Excel.Application.Windows(1).WindowState = xlMaximized
        Else
            'ExcelObj.Workbooks.Open AL_Dir("Program") & "BasePlateSpacingRules.xlsm"
            'ExcelObj.Application.Windows(1).Activate
            Call AL_OpenWithShell(AL_Dir("Program") & "BasePlateSpacingRules.xlsm")
        
        End If
'        Set oBk = oXL.Workbooks("BasePlateSpacingRules.xlsm")
'        If oBk Is Nothing Then
'        End If
EXCEL_Not_Open:
        If Err = -2147319765 Or Err = 429 Or Err = 462 Then
            'MsgBox "Excel not Ready, please make it ready and try again"
            Call AL_OpenWithShell(AL_Dir("Program") & "BasePlateSpacingRules.xlsm")
            Exit Sub
        End If

End Sub

Private Sub ComboBox3_Change()
    If ComboBox3.MatchFound Then
        loadAD
    Else
        'MsgBox "This alignment file does not exist."
        ComboBox3.ListIndex = -1
    End If
    ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    mypath = ProgramPath + "\AlignmentTools\DataTable\" + ComboBox5.Text + "\" ' Specify the path.
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    If ComboBox3.Text <> "" And (fso.FileExists(mypath + ComboBox3.Value)) Then
        SaveSetting "AlignmentTools", "PrjALD", ComboBox5.Text, ComboBox3.Text
    End If
    If ComboBox3.Text <> "" And (fso.FileExists(mypath + Mid(ComboBox3.Value, 1, 4) + "V.ALD")) Then
        ComboBox6.Value = Mid(ComboBox3.Value, 1, 4) + "V.ALD"
    End If
End Sub

' 1. First find which segment the projection point lies on, and compute its chainage and offset.
' 2. If the projection point is before the first segment or after the last, extend along a straight line, compute its chainage and offset, and store them in p() and w().
' 3. From 1. and 2., find the smallest offset and return it with its chainage.
Sub ChainageOffset(px, py, UnknowChainage, UnknowOffset) 'The old procedure was renamed OldChainageOffset; its algorithm cannot handle hairpin curves, and the new procedure improves on it.

'Find which segment the projection point lies on and compute its chainage and offset.
    ReDim p(0 To HBQuantity * 2) As Double
    ReDim w(0 To HBQuantity * 2) As Double
    Dim PrjPts As Integer 'Number of projection points
    
    Dim w1 As Double, w2 As Double
    Dim tp1 As Double
    
    PrjPts = 0
    
    For CurrentUKNIndex = 0 To HBQuantity - 2
    
        xx = Val(HB(CurrentUKNIndex).NE.Easting)
        yy = Val(HB(CurrentUKNIndex).NE.Northing)
        amzz = caldms(HB(CurrentUKNIndex).Azimuth)
        
        
        w1 = tw(xx, yy, amzz + 90, 0, px, py)  'Compare with the normal at the start point
        
        xx1 = Val(HB(CurrentUKNIndex + 1).NE.Easting)
        yy1 = Val(HB(CurrentUKNIndex + 1).NE.Northing)
        amzz1 = caldms(HB(CurrentUKNIndex + 1).Azimuth)
        
        w2 = tw(xx1, yy1, amzz1 + 90, 0, px, py) 'Compare with the normal at the end point
        
        If w1 * w2 > 0 Then
            If CurrentUKNIndex = 0 And w1 > 0 And w2 > 0 Then  'Before the first segment
                Asta = Val(HB(CurrentUKNIndex).Chainage)
                PrjPts = PrjPts + 1
                p(PrjPts) = tp(xx, yy, amzz, Asta, px, py)
                w(PrjPts) = tw(xx, yy, amzz, Asta, px, py)
            End If
            If CurrentUKNIndex = HAQuantity - 2 And w1 < 0 And w2 < 0 Then 'After the last segment
                xx = Val(HB(HAQuantity - 1).NE.Easting)
                yy = Val(HB(HAQuantity - 1).NE.Northing)
                amzz = caldms(HB(HAQuantity - 1).Azimuth)
                Asta = Val(HB(HAQuantity - 1).Chainage)
                PrjPts = PrjPts + 1
                p(PrjPts) = tp(xx, yy, amzz, Asta, px, py)
                w(PrjPts) = tw(xx, yy, amzz, Asta, px, py)
            End If
        Else
            PrjPts = PrjPts + 1 'w1 * w2 <= 0 means there is a projection point
            Call PWcal(CurrentUKNIndex, px, py, p(PrjPts), w(PrjPts))
        End If
         
    Next
    
    UnknowChainage = p(1)
    UnknowOffset = w(1)
    If PrjPts = 1 Then GoTo PWcalFinish
    
    'With two or more projection points, find the smallest offset and return it
    For a = 2 To PrjPts
        If Abs(w(a)) < Abs(UnknowOffset) Then
        UnknowChainage = p(a)
        UnknowOffset = w(a)
        End If
    Next
    
PWcalFinish:
End Sub

Sub PWcal(CurrentUKNIndex, px, py, UnknowChainage, UnknowOffset)
    Select Case HB(CurrentUKNIndex).TSC
    Case "TT", "CT", "ST"
        astaa = Val(HB(CurrentUKNIndex).Chainage)
        xx = Val(HB(CurrentUKNIndex).NE.Easting)
        yy = Val(HB(CurrentUKNIndex).NE.Northing)
        amzz = caldms(HB(CurrentUKNIndex).Azimuth)
        UnknowChainage = tp(xx, yy, amzz, astaa, px, py)
        UnknowOffset = tw(xx, yy, amzz, astaa, px, py)
    Case "TS", "SS"
        astaa = Val(HB(CurrentUKNIndex).Chainage)
        xx = Val(HB(CurrentUKNIndex).NE.Easting)
        yy = Val(HB(CurrentUKNIndex).NE.Northing)
        amzz = caldms(HB(CurrentUKNIndex).Azimuth)
            RR = Val(HB(CurrentUKNIndex + 1).RadiusCurveType)
            judg = Mid(HB(CurrentUKNIndex + 1).Azimuth, 1, 3) / 1 + Mid(HB(CurrentUKNIndex + 1).Azimuth, 5, 2) / 60 + Mid(HB(CurrentUKNIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(HB(CurrentUKNIndex).Azimuth, 1, 3) / 1 + Mid(HB(CurrentUKNIndex).Azimuth, 5, 2) / 60 + Mid(HB(CurrentUKNIndex).Azimuth, 8, 6) / 3600)
            If judg < 0 And Abs(judg) < 180 Then
                RR = -RR
            End If
            lss = Val(HB(CurrentUKNIndex).length)
        UnknowChainage = sp(astaa, RR, lss, amzz, xx, yy, px, py, HB(CurrentUKNIndex).RadiusCurveType)
        UnknowOffset = sw(astaa, RR, lss, amzz, xx, yy, px, py, HB(CurrentUKNIndex).RadiusCurveType)
    Case "SC", "CC", "TC", "DC"
        astaa = Val(HB(CurrentUKNIndex).Chainage)
        xx = Val(HB(CurrentUKNIndex).NE.Easting)
        yy = Val(HB(CurrentUKNIndex).NE.Northing)
        amzz = caldms(HB(CurrentUKNIndex).Azimuth)
        RR = Val(HB(CurrentUKNIndex).RadiusCurveType)
        judg = Sgn(tw(xx, yy, _
        caldms(HB(CurrentUKNIndex).Azimuth), 0, Val(HB(CurrentUKNIndex + 1).NE.Easting), Val(HB(CurrentUKNIndex + 1).NE.Northing)))
            If (judg < 0) Then
                RR = -RR
            End If
        UnknowChainage = CP(xx, yy, astaa, amzz, RR, px, py)
        UnknowOffset = CW(xx, yy, astaa, amzz, RR, px, py)
        errchk = Abs(2 * WorksheetFunction.PI() * RR)
        If UnknowChainage > (errchk + astaa) Then
        UnknowChainage = UnknowChainage - errchk
        End If
        

    Case "CS"
        If HB(CurrentUKNIndex + 1).TSC = "SC" Then
            astaa = Val(HB(CurrentUKNIndex).Chainage)
            xx = Val(HB(CurrentUKNIndex).NE.Easting)
            yy = Val(HB(CurrentUKNIndex).NE.Northing)
            alfaa1 = caldms(HB(CurrentUKNIndex).Azimuth)
                RR1 = Val(HB(CurrentUKNIndex - 1).RadiusCurveType)
                RR2 = Val(HB(CurrentUKNIndex + 1).RadiusCurveType)
                judg = Mid(HB(CurrentUKNIndex + 1).Azimuth, 1, 3) / 1 + Mid(HB(CurrentUKNIndex + 1).Azimuth, 5, 2) / 60 + Mid(HB(CurrentUKNIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(HB(CurrentUKNIndex).Azimuth, 1, 3) / 1 + Mid(HB(CurrentUKNIndex).Azimuth, 5, 2) / 60 + Mid(HB(CurrentUKNIndex).Azimuth, 8, 6) / 3600)
                If judg < 0 And Abs(judg) < 180 Then
                    RR1 = -RR1
                    RR2 = -RR2
                End If
                lee = Val(HB(CurrentUKNIndex).length)
         UnknowChainage = EP(xx, yy, astaa, alfaa1, lee, RR1, RR2, px, py, Trim(HB(CurrentUKNIndex).RadiusCurveType))
         UnknowOffset = EW(xx, yy, astaa, alfaa1, lee, RR1, RR2, px, py, Trim(HB(CurrentUKNIndex).RadiusCurveType))
       Else
            astaa = 0
            xx = Val(HB(CurrentUKNIndex + 1).NE.Easting)
            yy = Val(HB(CurrentUKNIndex + 1).NE.Northing)
                amzz = caldms(HB(CurrentUKNIndex + 1).Azimuth) + 180
                RR = Val(HB(CurrentUKNIndex - 1).RadiusCurveType)
                judg = Mid(HB(CurrentUKNIndex + 1).Azimuth, 1, 3) / 1 + Mid(HB(CurrentUKNIndex + 1).Azimuth, 5, 2) / 60 + Mid(HB(CurrentUKNIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(HB(CurrentUKNIndex).Azimuth, 1, 3) / 1 + Mid(HB(CurrentUKNIndex).Azimuth, 5, 2) / 60 + Mid(HB(CurrentUKNIndex).Azimuth, 8, 6) / 3600)
                If judg > 0 And Abs(judg) < 180 Then
                    RR = -RR
                End If
                lss = Val(HB(CurrentUKNIndex).length)
         UnknowChainage = Val(HB(CurrentUKNIndex).Chainage) + lss - sp(astaa, RR, lss, amzz, xx, yy, px, py, HB(CurrentUKNIndex).RadiusCurveType)
         UnknowOffset = -sw(astaa, RR, lss, amzz, xx, yy, px, py, HB(CurrentUKNIndex).RadiusCurveType)
        End If
    Case Else
    End Select
End Sub

Sub OldChainageOffset(px, py, UnknowChainage, UnknowOffset)
Dim w1 As Double, w2 As Double
Dim tp1 As Double
CurrentUKNIndex = 0
Start:
            xx = Val(Ha(CurrentUKNIndex).NE.Easting)
            yy = Val(Ha(CurrentUKNIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
        
        If Right(Ha(CurrentUKNIndex).TSC, 1) = "C" Then curRadius = Val(Ha(CurrentUKNIndex).RadiusCurveType)
        
        w1 = tw(xx, yy, amzz + 90, 0, px, py)  'Compare with the normal at the start point
        
            xx1 = Val(Ha(CurrentUKNIndex + 1).NE.Easting)
            yy1 = Val(Ha(CurrentUKNIndex + 1).NE.Northing)
            DD = Val(Mid(Ha(CurrentUKNIndex + 1).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentUKNIndex + 1).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentUKNIndex + 1).Azimuth, 8, 6))
            amzz1 = cdms(DD, MM, ss)
        
        w2 = tw(xx1, yy1, amzz1 + 90, 0, px, py) 'Compare with the normal at the end point
        
        If w1 * w2 > 0 Then
            CurrentUKNIndex = CurrentUKNIndex + 1
            GoTo Start
            If CurrentUKNIndex > HAQuantity Then
                MsgBox AL_T("msg.pleaseSelectTheCorrectAlignment")
                UnknowChainage = "OUT_OF_RANGE"
                Exit Sub
            End If
        End If
        
        tp1 = tp(xx1, yy1, amzz1 + 90, 0, px, py) 'Compare with the normal at the end point
        
        If Abs(tp1) > curRadius * 2 + 10 Then
            CurrentUKNIndex = CurrentUKNIndex + 1
            GoTo Start
            If CurrentUKNIndex > HAQuantity Then
                MsgBox AL_T("msg.pleaseSelectTheCorrectAlignment")
                UnknowChainage = "OUT_OF_RANGE"
                Exit Sub
            End If
        End If


    Select Case Ha(CurrentUKNIndex).TSC
    Case "TT", "CT", "ST"
        astaa = Val(Ha(CurrentUKNIndex).Chainage)
        xx = Val(Ha(CurrentUKNIndex).NE.Easting)
        yy = Val(Ha(CurrentUKNIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
        UnknowChainage = tp(xx, yy, amzz, astaa, px, py)
        UnknowOffset = tw(xx, yy, amzz, astaa, px, py)
    Case "TS", "SS"
        astaa = Val(Ha(CurrentUKNIndex).Chainage)
        xx = Val(Ha(CurrentUKNIndex).NE.Easting)
        yy = Val(Ha(CurrentUKNIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            RR = Val(Ha(CurrentUKNIndex + 1).RadiusCurveType)
            judg = Mid(Ha(CurrentUKNIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentUKNIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentUKNIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(Ha(CurrentUKNIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentUKNIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentUKNIndex).Azimuth, 8, 6) / 3600)
            If judg < 0 And Abs(judg) < 180 Then
                RR = -RR
            End If
            lss = Val(Ha(CurrentUKNIndex).length)
        UnknowChainage = sp(astaa, RR, lss, amzz, xx, yy, px, py, Ha(CurrentUKNIndex).RadiusCurveType)
        UnknowOffset = sw(astaa, RR, lss, amzz, xx, yy, px, py, Ha(CurrentUKNIndex).RadiusCurveType)
    Case "SC", "CC", "TC", "DC"
        astaa = Val(Ha(CurrentUKNIndex).Chainage)
        xx = Val(Ha(CurrentUKNIndex).NE.Easting)
        yy = Val(Ha(CurrentUKNIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            RR = Val(Ha(CurrentUKNIndex).RadiusCurveType)
            judg = Mid(Ha(CurrentUKNIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentUKNIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentUKNIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(Ha(CurrentUKNIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentUKNIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentUKNIndex).Azimuth, 8, 6) / 3600)
            If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
                RR = -RR
            End If
        UnknowChainage = CP(xx, yy, astaa, amzz, RR, px, py)
        UnknowOffset = CW(xx, yy, astaa, amzz, RR, px, py)
        errchk = Abs(2 * WorksheetFunction.PI() * RR)
        If UnknowChainage > (errchk + astaa) Then
        UnknowChainage = UnknowChainage - errchk
        End If
        

    Case "CS"
        If Ha(CurrentUKNIndex + 1).TSC = "SC" Then
            astaa = Val(Ha(CurrentUKNIndex).Chainage)
            xx = Val(Ha(CurrentUKNIndex).NE.Easting)
            yy = Val(Ha(CurrentUKNIndex).NE.Northing)
                DD = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 1, 3))
                MM = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 5, 2))
                ss = Val(Mid(Ha(CurrentUKNIndex).Azimuth, 8, 6))
                alfaa1 = cdms(DD, MM, ss)
                RR1 = Val(Ha(CurrentUKNIndex - 1).RadiusCurveType)
                RR2 = Val(Ha(CurrentUKNIndex + 1).RadiusCurveType)
                judg = Mid(Ha(CurrentUKNIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentUKNIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentUKNIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(Ha(CurrentUKNIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentUKNIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentUKNIndex).Azimuth, 8, 6) / 3600)
                If judg < 0 And Abs(judg) < 180 Then
                    RR1 = -RR1
                    RR2 = -RR2
                End If
                lee = Val(Ha(CurrentUKNIndex).length)
         UnknowChainage = EP(xx, yy, astaa, alfaa1, lee, RR1, RR2, px, py, Trim(Ha(CurrentUKNIndex).RadiusCurveType))
         UnknowOffset = EW(xx, yy, astaa, alfaa1, lee, RR1, RR2, px, py, Trim(Ha(CurrentUKNIndex).RadiusCurveType))
       Else
            astaa = 0
            xx = Val(Ha(CurrentUKNIndex + 1).NE.Easting)
            yy = Val(Ha(CurrentUKNIndex + 1).NE.Northing)
                DD = Val(Mid(Ha(CurrentUKNIndex + 1).Azimuth, 1, 3)) + 180
                MM = Val(Mid(Ha(CurrentUKNIndex + 1).Azimuth, 5, 2))
                ss = Val(Mid(Ha(CurrentUKNIndex + 1).Azimuth, 8, 6))
                amzz = cdms(DD, MM, ss)
                RR = Val(Ha(CurrentUKNIndex - 1).RadiusCurveType)
                judg = Mid(Ha(CurrentUKNIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentUKNIndex + 1).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentUKNIndex + 1).Azimuth, 8, 6) / 3600 - (Mid(Ha(CurrentUKNIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentUKNIndex).Azimuth, 5, 2) / 60 + Mid(Ha(CurrentUKNIndex).Azimuth, 8, 6) / 3600)
                If judg > 0 And Abs(judg) < 180 Then
                    RR = -RR
                End If
                lss = Val(Ha(CurrentUKNIndex).length)
         UnknowChainage = Val(Ha(CurrentUKNIndex).Chainage) + lss - sp(astaa, RR, lss, amzz, xx, yy, px, py, Ha(CurrentUKNIndex).RadiusCurveType)
         UnknowOffset = -sw(astaa, RR, lss, amzz, xx, yy, px, py, Ha(CurrentUKNIndex).RadiusCurveType)
        End If
    Case Else
    End Select
'    XU = Val(Ha(CurrentUKNIndex).Chainage)
'    XL = Val(Ha(CurrentUKNIndex).Chainage) + Val(Ha(CurrentUKNIndex).length)
'    If (XU - UnknowChainage) * (UnknowChainage - XL) < 0 Then
'        CurrentUKNIndex = CurrentUKNIndex + 1
'        If CurrentUKNIndex > HAQuantity Then
'            MsgBox "Please select the correct alignment."
'            UnknowChainage = "OUT_OF_RANGE"
'        Else
'                GoTo Start
'        End If
'    End If
'        If Abs(XU - UnknowChainage) < 0.0001 Then
'            CurrentUKNIndex = CurrentUKNIndex + 1
'            GoTo Start
'        End If

'        If Abs(UnknowOffset) > 1000 Then
        If Abs(UnknowOffset) > 45 * 2 Then
            CurrentUKNIndex = CurrentUKNIndex + 1
            GoTo Start
        End If
        If w1 = 0 Then UnknowChainage = Val(Ha(CurrentUKNIndex).Chainage)
        If w2 = 0 Then UnknowChainage = Val(Ha(CurrentUKNIndex + 1).Chainage)
End Sub

Private Sub ComboBox4_Change()
Select Case (ComboBox4.ListIndex)
Case 0
    stylec = 0
    styled = -1
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\style1.jpg")
Case 1
    stylec = 1
    styled = -1
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\style2.jpg")
Case 2
    stylec = -1
    styled = -1
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\style3.jpg")
Case 3
    stylec = 1
    styled = 1
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\style4.jpg")
Case 4
    stylec = 0
    styled = 1
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\style5.jpg")
Case 5
    stylec = -1
    styled = 1
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\style6.jpg")
Case 6
    stylec = 0
    styled = -2
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\depot1.jpg")
Case 7
    stylec = 1
    styled = -2
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\depot2.jpg")
Case 8
    stylec = -1
    styled = -2
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\depot3.jpg")
Case 9
    stylec = 1
    styled = 2
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\depot4.jpg")
Case 10
    stylec = 0
    styled = 2
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\depot5.jpg")
Case 11
    stylec = -1
    styled = 2
    Image1.Picture = LoadPicture(ProgramPath + "\AlignmentTools\Program\depot6.jpg")
Case Else
End Select
End Sub



Private Sub ComboBox5_Change()
    ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(ProgramPath + "\AlignmentTools\DataTable\" + ComboBox5.Text) = False Then
        PrjName = GetSetting(appName:="AlignmentTools", Section:="PrjName", _
                           key:="PrjName", Default:="123")
        If PrjName = "123" Or PrjName = "" Then
            ComboBox5.ListIndex = 0
        Else
            ComboBox5.Value = PrjName
        End If
    End If
    ComboBox3.Clear
    mypath = ProgramPath + "\AlignmentTools\DataTable\" + ComboBox5.Text + "\" ' Specify the path.
    Myname = DirFirst(mypath + "*.ald") ' Find the first subdirectory.
    Do While Myname <> ""   ' Run the loop.
        ' Skip the current and parent directories.
        If Myname <> "." And Myname <> ".." Then
            ' Use a bit comparison to make sure MyName is a directory.
    
            If Mid(Myname, 5, 1) = "H" Or Mid(Myname, 5, 1) = "h" Then
                ComboBox3.AddItem Myname  ' Display the directory name.
    '            ActiveCell.Value = myname
    '            ActiveCell.offset(1, 0).Activate
            End If
        End If
        Myname = DirNext()    ' Find the next directory.
    Loop
    
    ComboBox6.Clear
    mypath = ProgramPath + "\AlignmentTools\DataTable\" + ComboBox5.Text + "\" ' Specify the path.
    Myname = DirFirst(mypath + "*.ald") ' Find the first subdirectory.
    Do While Myname <> ""   ' Run the loop.
        ' Skip the current and parent directories.
        If Myname <> "." And Myname <> ".." Then
            ' Use a bit comparison to make sure MyName is a directory.
    
            If Mid(Myname, 5, 1) = "V" Or Mid(Myname, 5, 1) = "v" Then
                ComboBox6.AddItem Myname  ' Display the directory name.
    '            ActiveCell.Value = myname
    '            ActiveCell.offset(1, 0).Activate
            End If
        End If
        Myname = DirNext()    ' Find the next directory.
    Loop
    If ComboBox3.ListCount = 0 Then
        Open AL_ANSIPath(mypath + "X101H.ALD") For Random As #1
        Close #1
    End If
    If ComboBox6.ListCount = 0 Then
        Open AL_ANSIPath(mypath + "X101V.ALD") For Random As #1
        Close #1
    End If


    AldName = GetSetting(appName:="AlignmentTools", Section:="PrjALD", _
                       key:=ComboBox5.Text, Default:="123")
    If AldName = "123" Or AldName = "" Then
        ComboBox3.ListIndex = -1
    Else
        ComboBox3.Value = AldName
    End If
    If ComboBox3.Text <> "" And (fso.FileExists(mypath + Mid(ComboBox3.Value, 1, 4) + "V.ALD")) Then
        ComboBox6.Value = Mid(ComboBox3.Value, 1, 4) + "V.ALD"
    Else
        ComboBox6.ListIndex = -1
    End If
    If (ComboBox5.Text <> "" And AL_IsDir(ProgramPath + "\AlignmentTools\DataTable\" + ComboBox5.Text)) Then
        SaveSetting "AlignmentTools", "PrjName", "PrjName", ComboBox5.Text
    End If
End Sub

Private Sub ComboBox6_Change()
    If ComboBox6 <> "" Then
        If ComboBox6.MatchFound Then
            loadVAD
        Else
            MsgBox AL_T("msg.thisAlignmentFileDoesNot")
            ComboBox6.ListIndex = -1
        End If
    End If
End Sub

Private Sub ComboRoute_Change()
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    mypath = ProgramPath + "\AlignmentTools\DataTable\"  ' Specify the path.
    Dim XDoc As DOMDocument, root As Object, elem As Object
    Set XDoc = CreateObject("MSXML2.DOMDocument")
'    Set root = XDoc.createElement("RFSpacing")
'    XDoc.appendChild root
     
    XDoc.Load mypath + "RFSpacingRule.xml"
    
    Set Route = XDoc.SelectSingleNode("./RFSpacing/route[@name='" + ComboRoute.Value + "']")
    If Route Is Nothing Then
        ComboRoute.ListIndex = 0
        Exit Sub
    End If
    PreDistance = Val(Route.getAttribute("PreDistance"))
    c = Split(Route.LastChild.Text, vbLf) 'Saved with vbCrLf but only vbLf remains after reading back
    ruleItemQuantity = UBound(c)
    ReDim RuleArray(1 To ruleItemQuantity + 1, 1 To 5)
    rulestr = AL_T("txt.fastenerSpacingRules")
    For a = 0 To ruleItemQuantity
        d = Split(c(a), ",")
        For b = 1 To 5
            RuleArray(a + 1, b) = Val(d(b - 1))
        Next
        rulestr = rulestr & str(d(0)) & "m"
        rulestr = rulestr & ChrW(d(1))
        rulestr = rulestr & "R"
        rulestr = rulestr & ChrW(d(2))
        rulestr = rulestr & str(d(3)) & "m,"
        rulestr = rulestr & str(d(4)) & "mm; "
    Next
    rulestr = Replace(rulestr, "< 1E+20m", "= " & ChrW(8734))
    rulestr = Replace(rulestr, " 0m", "0")
    ruleItemQuantity = ruleItemQuantity + 1
    rulestr = rulestr & AL_T("txt.beforeTcAfterCt") & str(PreDistance) & "m" & AL_T("txt.reactionSpacingIsRequiredIn")
    ComboRoute.ControlTipText = rulestr
End Sub

Private Sub CommandButton10_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
    frmChainageMark.Hide
    zcenter(2) = 0
    For a = 0 To HAQuantity - 1
    If Len(Trim(Ha(a).Chainage)) <> 0 Then
    TextHeight = TextBox7.Value
        
    Open AL_ANSIPath(mypath + "TrackName.ALD") For Random As #1 Len = Len(tn)
'    Do
'        Get #1, , tn
'        If tn.Index = UCase(Mid(ComboBox3.Text, 1, 4)) Then
'        notext = Trim(tn.Name1)
'        Exit Do
'        End If
'    Loop Until EOF(1)
    Close #1
    
        notext = Mid(ComboBox3.Text, 2, 3)
    
    zcenter(0) = Val(Ha(a).NE.Easting)
    zcenter(1) = Val(Ha(a).NE.Northing)
    Set doc = ThisDrawing.Application.ActiveDocument
    AcadApplication.ZoomCenter zcenter, 50
Again:
    On Error Resume Next
    p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
    If Err <> 0 Then
        GoTo Again
    Else
restyle:
    
    Call ChainageOffset(p2(0), p2(1), dummy, unoffset)
    
    If notext = "HSRM" Then
     notext = "HSR"
    End If
    
'    Call ChainageMark(HA(a).TSC + " ", Val(HA(a).Chainage), notext, 0, UNOffset, stylec, styled, TextHeight)
    Set anobj1 = ThisDrawing.ModelSpace.AddLine(p2, zcenter)
    Set anobj2 = ThisDrawing.ModelSpace.AddCircle(zcenter, 0.25)
Select Case ComboBox4.ListIndex
Case 0, 2, 6, 9
    blockName = "MAINPT1"
Case 4, 5, 10, 11
    blockName = "MAINPT2"
Case 1, 7
    blockName = "MAINPT2"
    stylec = -1
Case 3, 8
    blockName = "MAINPT1"
    stylec = -1
Case Else
End Select
                DD = Val(Mid(Ha(a).Azimuth, 1, 3))
                MM = Val(Mid(Ha(a).Azimuth, 5, 2))
                ss = Val(Mid(Ha(a).Azimuth, 8, 6))
                insangle = WorksheetFunction.Radians(90 - cdms(DD, MM, ss) + stylec * 90 + 180)
    Set anObj = ThisDrawing.ModelSpace.InsertBlock(p2, blockName, 1 / 200 * TextBox5.Value, 1 / 200 * TextBox5.Value, 1 / 200 * TextBox5.Value, insangle)
     attribs = anObj.GetAttributes
            Set attref = attribs(0)
           attref.TextString = Mid(Ha(a).Azimuth, 1, 3) + "%%d" + Mid(Ha(a).Azimuth, 5, 2) + Chr(39) + Mid(Ha(a).Azimuth, 8, 6) + Chr(34)
            Set attref = attribs(1)
           attref.TextString = Format(Val(Ha(a).NE.Easting), "0.00000")
            Set attref = attribs(2)
           attref.TextString = Format(Val(Ha(a).NE.Northing), "0.00000")
            Set attref = attribs(3)
           attref.TextString = Ha(a).TSC + " " + Format(Val(Ha(a).Chainage), "0+000.00000")
           If a > 0 Then
            Set attref = attribs(4)
           attref.TextString = "LC=" + Format(Val(Ha(a - 1).length), "0.00000")
            
            Set attref = attribs(9)
           attref.TextString = "CANT=0mm"
         

           If IsNumeric(Ha(a - 1).RadiusCurveType) Then
        judg = caldms(Ha(a).Azimuth) - caldms(Ha(a - 1).Azimuth)
        If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
            RR = -Val(Ha(a - 1).RadiusCurveType)
        Else
            RR = Val(Ha(a - 1).RadiusCurveType)
        End If
            Set attref = attribs(5)
           attref.TextString = "R=" + Trim(str(RR))
           Else
            Set attref = attribs(5)
           attref.TextString = Ha(a - 1).RadiusCurveType
           End If
           Else
           
            Set attref = attribs(4)
           attref.TextString = ""
            Set attref = attribs(5)
           attref.TextString = ""
           
           End If
           If Trim(Ha(a).length) <> "" Then
            Set attref = attribs(7)
           attref.TextString = "LC=" + Format(Val(Ha(a).length), "0.00000")
           If IsNumeric(Ha(a).RadiusCurveType) Then
        judg = caldms(Ha(a + 1).Azimuth) - caldms(Ha(a).Azimuth)
        If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
            RR = -Val(Ha(a).RadiusCurveType)
        Else
            RR = Val(Ha(a).RadiusCurveType)
        End If
            Set attref = attribs(8)
           attref.TextString = "R=" + Trim(str(RR))
           Else
            Set attref = attribs(8)
           attref.TextString = Ha(a).RadiusCurveType
           End If
           Else
           
            Set attref = attribs(7)
           attref.TextString = ""
            Set attref = attribs(8)
           attref.TextString = ""
           
           End If
            Set attref = attribs(6)
           attref.TextString = notext
Select Case ComboBox4.ListIndex
Case 1
            Set attref = attribs(4)
           tempstr1 = attref.TextString
            Set attref = attribs(5)
           tempstr2 = attref.TextString
            Set attref = attribs(7)
           tempstr3 = attref.TextString
            Set attref = attribs(8)
           tempstr4 = attref.TextString
            Set attref = attribs(4)
           attref.TextString = tempstr3
            Set attref = attribs(5)
           attref.TextString = tempstr4
            Set attref = attribs(7)
           attref.TextString = tempstr1
            Set attref = attribs(8)
           attref.TextString = tempstr2
Case Else
End Select
If unoffset > 0 Then
Select Case ComboBox4.ListIndex
Case 0, 1, 2, 3
            Set attref = attribs(4)
           tempstr1 = attref.TextString
            Set attref = attribs(5)
           tempstr2 = attref.TextString
            Set attref = attribs(7)
           tempstr3 = attref.TextString
            Set attref = attribs(8)
           tempstr4 = attref.TextString
            Set attref = attribs(4)
           attref.TextString = tempstr3
            Set attref = attribs(5)
           attref.TextString = tempstr4
            Set attref = attribs(7)
           attref.TextString = tempstr1
            Set attref = attribs(8)
           attref.TextString = tempstr2
Case Else
End Select
End If
          
    End If
    p1 = ThisDrawing.Utility.GetString(1, NL & "<Enter> to accept (U)ndo,(C)ancel,(S)tyle: ")
    Select Case (p1)
    Case "u", "U"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        GoTo Again
    Case "s", "S"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        frmChainageMark.show
        GoTo restyle
    Case "c", "C"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
    Case Else
    End Select
    
    
    End If
    Next
    Unload Me

End Sub

Private Sub CommandButton11_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
    frmChainageMark.Hide
    TextHeight = TextBox7.Value
        
    Open AL_ANSIPath(mypath + "TrackName.ALD") For Random As #1 Len = Len(tn)
    Do
        Get #1, , tn
        If tn.index = UCase(Mid(ComboBox3.Text, 1, 4)) Then
        notext = Trim(tn.Name1)
        Exit Do
        End If
    Loop Until EOF(1)
    Close #1
    
    
    p1 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.point"))
Again:
    On Error Resume Next
    p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
    If Err <> 0 Then
        GoTo Again
    Else
restyle:
    
    Call ChainageOffset(p1(0), p1(1), unchainage, unoffset)
    Call CalXYA(unchainage, d1, d2, d3, Azimuth)
    
    If notext = "HSRM" Then
    If unoffset > 0 Then
     notext = "NB"
    End If
    If unoffset < 0 Then
     notext = "SB"
    End If
    End If
    
'    Call ChainageMark(HA(a).TSC + " ", Val(HA(a).Chainage), notext, 0, UNOffset, stylec, styled, TextHeight)
    Set anobj1 = ThisDrawing.ModelSpace.AddLine(p2, p1)
    Set anobj2 = ThisDrawing.ModelSpace.AddCircle(p1, 0.25)
Select Case ComboBox4.ListIndex
Case 0, 2, 6, 9
    blockName = "IP1"
Case 4, 5, 10, 11
    blockName = "IP2"
Case 1, 7
    blockName = "IP2"
    stylec = -1
Case 3, 8
    blockName = "IP1"
    stylec = -1
Case Else
End Select
                insangle = WorksheetFunction.Radians(90 - Azimuth + stylec * 90)
    Set anObj = ThisDrawing.ModelSpace.InsertBlock(p2, blockName, 0.4 / 200 * TextBox5.Value, 0.4 / 200 * TextBox5.Value, 0.4 / 200 * TextBox5.Value, insangle)
     attribs = anObj.GetAttributes
            Set attref = attribs(0)
           attref.TextString = Format(p1(0), "0.00000")
            Set attref = attribs(1)
           attref.TextString = Format(p1(1), "0.00000")
            Set attref = attribs(2)
           attref.TextString = "CH " + Format(unchainage, "0+000.00000") + "(" + notext + ")"
           
    End If
    p3 = ThisDrawing.Utility.GetString(1, NL & "<Enter> to accept (U)ndo,(C)ancel,(S)tyle: ")
    Select Case (p3)
    Case "u", "U"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        GoTo Again
    Case "s", "S"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        frmChainageMark.show
        GoTo restyle
    Case "c", "C"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
    Case Else
    End Select
    Unload Me


End Sub

Private Sub CommandButton12_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
    frmChainageMark.Hide
    zcenter(2) = 0
    For a = 0 To HAQuantity - 1
    If Len(Trim(Ha(a).Chainage)) <> 0 Then
    TextHeight = TextBox7.Value
        
    Open AL_ANSIPath(mypath + "TrackName.ALD") For Random As #1 Len = Len(tn)
    Do
        Get #1, , tn
        If tn.index = UCase(Mid(ComboBox3.Text, 1, 4)) Then
        notext = Trim(tn.Name1)
        Exit Do
        End If
    Loop Until EOF(1)
    Close #1
    
    
    zcenter(0) = Val(Ha(a).NE.Easting)
    zcenter(1) = Val(Ha(a).NE.Northing)
    Set doc = ThisDrawing.Application.ActiveDocument
    AcadApplication.ZoomCenter zcenter, 50
Again:
    On Error Resume Next
    p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
    If Err <> 0 Then
        GoTo Again
    Else
restyle:
    
    Call ChainageOffset(p2(0), p2(1), dummy, unoffset)
    
    If notext = "HSRM" Then
     notext = "HSR"
    End If
    
'    Call ChainageMark(HA(a).TSC + " ", Val(HA(a).Chainage), notext, 0, UNOffset, stylec, styled, TextHeight)
    Set anobj1 = ThisDrawing.ModelSpace.AddLine(p2, zcenter)
    Set anobj2 = ThisDrawing.ModelSpace.AddCircle(zcenter, 0.25)
Select Case ComboBox4.ListIndex
Case 0, 2, 6, 9
    blockName = "MAINLINEPT1"
Case 4, 5, 10, 11
    blockName = "MAINLINEPT2"
Case 1, 7
    blockName = "MAINLINEPT2"
    stylec = -1
Case 3, 8
    blockName = "MAINLINEPT1"
    stylec = -1
Case Else
End Select
                DD = Val(Mid(Ha(a).Azimuth, 1, 3))
                MM = Val(Mid(Ha(a).Azimuth, 5, 2))
                ss = Val(Mid(Ha(a).Azimuth, 8, 6))
                insangle = WorksheetFunction.Radians(90 - cdms(DD, MM, ss) + stylec * 90)
    Set anObj = ThisDrawing.ModelSpace.InsertBlock(p2, blockName, 0.35 / 200 * TextBox5.Value, 0.35 / 200 * TextBox5.Value, 0.35 / 200 * TextBox5.Value, insangle)
     attribs = anObj.GetAttributes
            Set attref = attribs(0)
           attref.TextString = Mid(Ha(a).Azimuth, 1, 3) + "%%d" + Mid(Ha(a).Azimuth, 5, 2) + Chr(39) + Mid(Ha(a).Azimuth, 8, 6) + Chr(34)
            Set attref = attribs(1)
           attref.TextString = Format(Val(Ha(a).NE.Easting), "0.00000")
            Set attref = attribs(2)
           attref.TextString = Format(Val(Ha(a).NE.Northing), "0.00000")
            Set attref = attribs(3)
           attref.TextString = Ha(a).TSC + " " + Format(Val(Ha(a).Chainage), "0+000.00000")
           If a > 0 Then
            Set attref = attribs(4)
           attref.TextString = "LC=" + Format(Val(Ha(a - 1).length), "0.00000")
           If IsNumeric(Ha(a - 1).RadiusCurveType) Then
        judg = caldms(Ha(a).Azimuth) - caldms(Ha(a - 1).Azimuth)
        If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
            RR = -Val(Ha(a - 1).RadiusCurveType)
        Else
            RR = Val(Ha(a - 1).RadiusCurveType)
        End If
            Set attref = attribs(5)
           attref.TextString = "R=" + Trim(str(RR))
           Else
            Set attref = attribs(5)
           attref.TextString = Ha(a - 1).RadiusCurveType
           End If
           Else
           
            Set attref = attribs(4)
           attref.TextString = ""
            Set attref = attribs(5)
           attref.TextString = ""
           
           End If
           If Trim(Ha(a).length) <> "" Then
            Set attref = attribs(7)
           attref.TextString = "LC=" + Format(Val(Ha(a).length), "0.00000")
           If IsNumeric(Ha(a).RadiusCurveType) Then
        judg = caldms(Ha(a + 1).Azimuth) - caldms(Ha(a).Azimuth)
        If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
            RR = -Val(Ha(a).RadiusCurveType)
        Else
            RR = Val(Ha(a).RadiusCurveType)
        End If
            Set attref = attribs(8)
           attref.TextString = "R=" + Trim(str(RR))
           Else
            Set attref = attribs(8)
           attref.TextString = Ha(a).RadiusCurveType
           End If
           Else
           
            Set attref = attribs(7)
           attref.TextString = ""
            Set attref = attribs(8)
           attref.TextString = ""
           
           End If
            Set attref = attribs(6)
           attref.TextString = notext
Select Case ComboBox4.ListIndex
Case 1
            Set attref = attribs(4)
           tempstr1 = attref.TextString
            Set attref = attribs(5)
           tempstr2 = attref.TextString
            Set attref = attribs(7)
           tempstr3 = attref.TextString
            Set attref = attribs(8)
           tempstr4 = attref.TextString
            Set attref = attribs(4)
           attref.TextString = tempstr3
            Set attref = attribs(5)
           attref.TextString = tempstr4
            Set attref = attribs(7)
           attref.TextString = tempstr1
            Set attref = attribs(8)
           attref.TextString = tempstr2
Case Else
End Select
If unoffset > 0 Then
Select Case ComboBox4.ListIndex
Case 0, 1, 2, 3
            Set attref = attribs(4)
           tempstr1 = attref.TextString
            Set attref = attribs(5)
           tempstr2 = attref.TextString
            Set attref = attribs(7)
           tempstr3 = attref.TextString
            Set attref = attribs(8)
           tempstr4 = attref.TextString
            Set attref = attribs(4)
           attref.TextString = tempstr3
            Set attref = attribs(5)
           attref.TextString = tempstr4
            Set attref = attribs(7)
           attref.TextString = tempstr1
            Set attref = attribs(8)
           attref.TextString = tempstr2
Case Else
End Select
End If
          
    End If
    p1 = ThisDrawing.Utility.GetString(1, NL & "<Enter> to accept (U)ndo,(C)ancel,(S)tyle: ")
    Select Case (p1)
    Case "u", "U"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        GoTo Again
    Case "s", "S"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        frmChainageMark.show
        GoTo restyle
    Case "c", "C"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
    Case Else
    End Select
    
    
    End If
    Next
    Unload Me

End Sub

Private Sub CommandButton14_Click()
Dim pt(0 To 2) As Double
pt(2) = 0
OriginPoint(0) = 0
OriginPoint(1) = 0
OriginPoint(2) = 0
StartCh = (Int(Val(Ha(0).Chainage) / 50) + 1) * 50
Endch = (Int(Val(Ha(HAQuantity - 1).Chainage) / 50)) * 50
For a = StartCh To Endch Step 50
    Call CalXYA(a, 1.333, pt(0), pt(1), tangle)
    Set anObj = ThisDrawing.ModelSpace.AddText(Format(a, "0+000."), pt, 0.7)
            insertionAng = WorksheetFunction.Radians(90 - tangle)
            anObj.Rotate pt, insertionAng
            anObj.Layer = "36"
            anObj.color = acYellow
            anObj.ScaleFactor = 0.75
            anObj.VerticalAlignment = acVerticalAlignmentMiddle
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, pt
    Call CalXYA(a, 0, pt(0), pt(1), tangle)
        Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt, "100M", 0.5, 0.5, 0.5, insertionAng)
        anObj.Layer = "36"
Next
End Sub

Private Sub CommandButton15_Click()
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\50mbatch.txt") For Input As #3
Do
    Line Input #3, AldName
    ComboBox3.Text = AldName
    Call CommandButton14_Click
Loop Until EOF(3)
Close #3
End Sub

Private Sub CommandButton16_Click()
Dim bname As String, fname As String
bname = "VATree"
If Not BlockExist(bname) Then
    fname = ProgramPath + "\AlignmentTools\Program\Blocks\Blocks.dwg"
    Call CopyBlock(fname, bname)
End If

        Select Case (Mid(ComboBox3.Text, 4, 1))
        Case "u", "U"
            notext = " UP"
        Case "d", "D"
            notext = " DN"
        Case "c", "C"
            notext = " RE"
        Case "p", "P"
            notext = " DE"
        Case Else
        End Select
        
        If ComboBox4.ListIndex >= 6 Then
            ud = -1
            R = 6
            S = 7
            t = 8
            u = 9
            v = 4
            w = 2
        Else
            ud = 1
            R = 6
            S = 7
            t = 8
            u = 9
            v = 2
            w = 4
        End If
        
        a = 0
        If Val(VA(a).Chainage) >= Val(Ha(0).Chainage) And Val(VA(a).Chainage) < Val(Ha(HAQuantity - 1).Chainage) Then
            Call CalXYA(Val(VA(a).Chainage), 0, RetEasting, RetNorthing, RetAzimuth)

            pt1(0) = RetEasting
            pt1(1) = RetNorthing
            pt1(2) = 0
            Call CalXYA(Val(VA(a).Chainage), -17.5418 * ud, RetEasting, RetNorthing, RetAzimuth)
            pt2(0) = RetEasting
            pt2(1) = RetNorthing
            pt2(2) = 0
            Call CalXYA(Val(VA(a).Chainage), -16.3022 * ud, RetEasting, RetNorthing, RetAzimuth)
            pt3(0) = RetEasting
            pt3(1) = RetNorthing
            pt3(2) = 0

            Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, "VATree", 1, 1, 1, WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud))
            attribs = anObj.GetAttributes
            Properties = anObj.GetDynamicBlockProperties
            Set attref = attribs(0)
            attref.TextString = Format(Val(VA(a).Chainage), "0+000.000") + " " + notext
            Set attref = attribs(1)
            attref.TextString = "EL=" + Format(Val(VA(a).Elevation), "0.000") + "m"
            Set attref = attribs(2)
            attref.TextString = " "
            Set attref = attribs(3)
            attref.TextString = " "
            Set attref = attribs(4)
            attref.TextString = " "
            Set attref = attribs(5)
            attref.TextString = " "
            Set attref = attribs(R)
            attref.TextString = " "
            ang = 0
            attref.Rotation = ang
            Pt4(0) = pt2(0) - 3# * Cos(ang) * ud
            Pt4(1) = pt2(1) - 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            Set attref = attribs(S)
            attref.TextString = " "
            ang = 0
            attref.Rotation = ang
            Pt4(0) = pt3(0) - 3# * Cos(ang) * ud
            Pt4(1) = pt3(1) - 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            Set attref = attribs(t)
            attref.TextString = "Slope=" + Format(Val(VA(a + 1).Grade), "0.000") + "%"
            ang = WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud) - WorksheetFunction.PI() / 2 + (Val(VA(a + 1).Grade) / 10#)
            attref.Rotation = ang
            Pt4(0) = pt2(0) + 3# * Cos(ang) * ud
            Pt4(1) = pt2(1) + 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            If VAQuantity = 2 Then
                d = 1
            Else
                d = a + 2
            End If

            Set attref = attribs(u)
            attref.TextString = Format(Val(VA(d).Chainage) - Val(VA(a).Chainage), "0.000") + "m"
            ang = WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud) - WorksheetFunction.PI() / 2 + (Val(VA(a + 1).Grade) / 10#)
            attref.Rotation = ang
            Pt4(0) = pt3(0) + 3# * Cos(ang) * ud
            Pt4(1) = pt3(1) + 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            
            Properties(v).Value = 0#
            Properties(w).Value = WorksheetFunction.PI() / 2 + (Val(VA(a + 1).Grade) / 10#) * ud
            
            For b = 0 To 9
                Set attref = attribs(b)
                attref.Rotation = attref.Rotation + WorksheetFunction.PI() * (1 - ud) / 2
            Next
            
        End If
If VAQuantity >= 2 Then
    For a = 2 To VAQuantity - 1 Step 3
        If Val(VA(a).Chainage) > Val(Ha(0).Chainage) And Val(VA(a).Chainage) < Val(Ha(HAQuantity - 1).Chainage) Then
            Call CalXYA(Val(VA(a).Chainage), 0, RetEasting, RetNorthing, RetAzimuth)

            pt1(0) = RetEasting
            pt1(1) = RetNorthing
            pt1(2) = 0
            Call CalXYA(Val(VA(a).Chainage), -17.5418 * ud, RetEasting, RetNorthing, RetAzimuth)
            pt2(0) = RetEasting
            pt2(1) = RetNorthing
            pt2(2) = 0
            Call CalXYA(Val(VA(a).Chainage), -16.3022 * ud, RetEasting, RetNorthing, RetAzimuth)
            pt3(0) = RetEasting
            pt3(1) = RetNorthing
            pt3(2) = 0

            Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, "VATree", 1, 1, 1, WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud))
            attribs = anObj.GetAttributes
            Properties = anObj.GetDynamicBlockProperties
            Set attref = attribs(0)
            attref.TextString = "PVI " + Format(Val(VA(a).Chainage), "0+000.000") + " " + notext
            Set attref = attribs(1)
            attref.TextString = "EL=" + Format(Val(VA(a).eli), "0.000") + "m"
            Set attref = attribs(2)
            attref.TextString = "R=" + Format(Val(VA(a).KValue) * 100, "0.000") + "m"
            Set attref = attribs(3)
            attref.TextString = "BVC-PVI=" + Format(Val(VA(a).Chainage) - Val(VA(a - 1).Chainage), "0.000") + "m"
            Set attref = attribs(4)
            attref.TextString = "PVI-EVC=" + Format(Val(VA(a + 1).Chainage) - Val(VA(a).Chainage), "0.000") + "m"
            Set attref = attribs(5)
            attref.TextString = "Mo=" + Format(Val(VA(a).mo), "0.000") + "m"
            Set attref = attribs(R)
            attref.TextString = "Slope=" + Format(Val(VA(a - 1).Grade), "0.000") + "%"
            ang = WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud) - WorksheetFunction.PI() / 2 + (Val(VA(a - 1).Grade) / 10#)
            attref.Rotation = ang
            Pt4(0) = pt2(0) - 3# * Cos(ang) * ud
            Pt4(1) = pt2(1) - 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            d = a - 3
            If d < 0 Then d = 0
            Set attref = attribs(S)
            attref.TextString = Format(Val(VA(a).Chainage) - Val(VA(d).Chainage), "0.000") + "m"
            ang = WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud) - WorksheetFunction.PI() / 2 + (Val(VA(a - 1).Grade) / 10#)
            attref.Rotation = ang
            Pt4(0) = pt3(0) - 3# * Cos(ang) * ud
            Pt4(1) = pt3(1) - 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            Set attref = attribs(t)
            attref.TextString = "Slope=" + Format(Val(VA(a + 1).Grade), "0.000") + "%"
            ang = WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud) - WorksheetFunction.PI() / 2 + (Val(VA(a + 1).Grade) / 10#)
            attref.Rotation = ang
            Pt4(0) = pt2(0) + 3# * Cos(ang) * ud
            Pt4(1) = pt2(1) + 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            d = a + 3
            If d = VAQuantity Then d = VAQuantity - 1
            Set attref = attribs(u)
            attref.TextString = Format(Val(VA(d).Chainage) - Val(VA(a).Chainage), "0.000") + "m"
            ang = WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud) - WorksheetFunction.PI() / 2 + (Val(VA(a + 1).Grade) / 10#)
            attref.Rotation = ang
            Pt4(0) = pt3(0) + 3# * Cos(ang) * ud
            Pt4(1) = pt3(1) + 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            
            Properties(v).Value = WorksheetFunction.PI() / 2 - (Val(VA(a - 1).Grade) / 10#) * ud
            Properties(w).Value = WorksheetFunction.PI() / 2 + (Val(VA(a + 1).Grade) / 10#) * ud
            
            For b = 0 To 9
                Set attref = attribs(b)
                attref.Rotation = attref.Rotation + WorksheetFunction.PI() * (1 - ud) / 2
            Next
            
        End If
    Next
    End If
        a = VAQuantity - 1
        If Val(VA(a).Chainage) > Val(Ha(0).Chainage) And Val(VA(a).Chainage) <= Val(Ha(HAQuantity - 1).Chainage) Then
            Call CalXYA(Val(VA(a).Chainage), 0, RetEasting, RetNorthing, RetAzimuth)

            pt1(0) = RetEasting
            pt1(1) = RetNorthing
            pt1(2) = 0
            Call CalXYA(Val(VA(a).Chainage), -17.5418 * ud, RetEasting, RetNorthing, RetAzimuth)
            pt2(0) = RetEasting
            pt2(1) = RetNorthing
            pt2(2) = 0
            Call CalXYA(Val(VA(a).Chainage), -16.3022 * ud, RetEasting, RetNorthing, RetAzimuth)
            pt3(0) = RetEasting
            pt3(1) = RetNorthing
            pt3(2) = 0

            Set anObj = ThisDrawing.ModelSpace.InsertBlock(pt1, "VATree", 1, 1, 1, WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud))
            attribs = anObj.GetAttributes
            Properties = anObj.GetDynamicBlockProperties
            Set attref = attribs(0)
            attref.TextString = Format(Val(VA(a).Chainage), "0+000.000") + " " + notext
            Set attref = attribs(1)
            attref.TextString = "EL=" + Format(Val(VA(a).Elevation), "0.000") + "m"
            Set attref = attribs(2)
            attref.TextString = " "
            Set attref = attribs(3)
            attref.TextString = " "
            Set attref = attribs(4)
            attref.TextString = " "
            Set attref = attribs(5)
            attref.TextString = " "
            Set attref = attribs(R)
            attref.TextString = "Slope=" + Format(Val(VA(a - 1).Grade), "0.000") + "%"
            ang = WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud) - WorksheetFunction.PI() / 2 + (Val(VA(a - 1).Grade) / 10#)
            attref.Rotation = ang
            Pt4(0) = pt2(0) - 3# * Cos(ang) * ud
            Pt4(1) = pt2(1) - 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            If a = 1 Then
                d = 0
            Else
                d = a - 2
            End If
            Set attref = attribs(S)
            attref.TextString = Format(Val(VA(a).Chainage) - Val(VA(d).Chainage), "0.000") + "m"
            ang = WorksheetFunction.Radians(90 - RetAzimuth + 90 * ud) - WorksheetFunction.PI() / 2 + (Val(VA(a - 1).Grade) / 10#)
            attref.Rotation = ang
            Pt4(0) = pt3(0) - 3# * Cos(ang) * ud
            Pt4(1) = pt3(1) - 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            Set attref = attribs(t)
            attref.TextString = " "
            ang = 0
            attref.Rotation = ang
            Pt4(0) = pt2(0) + 3# * Cos(ang) * ud
            Pt4(1) = pt2(1) + 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            Set attref = attribs(u)
            attref.TextString = " "
            ang = 0
            attref.Rotation = ang
            Pt4(0) = pt3(0) + 3# * Cos(ang) * ud
            Pt4(1) = pt3(1) + 3# * Sin(ang) * ud
            attref.TextAlignmentPoint = Pt4
            
            Call CalXYA(Val(VA(a).Chainage), -(20.7677 + 1.229) * ud, RetEasting, RetNorthing, RetAzimuth)
            Pt4(0) = RetEasting
            Pt4(1) = RetNorthing
            Pt4(2) = 0
            Set attref = attribs(0)
            attref.TextAlignmentPoint = Pt4
            
            Properties(v).Value = WorksheetFunction.PI() / 2 - (Val(VA(a - 1).Grade) / 10#) * ud
            Properties(w).Value = 0#
            
            For b = 0 To 9
                Set attref = attribs(b)
                attref.Rotation = attref.Rotation + WorksheetFunction.PI() * (1 - ud) / 2
            Next
            
        End If

End Sub

Private Sub CommandButton17_Click()
    Dim xdataType As Variant
    Dim xdataValue As Variant
    Dim DataType(0 To 5) As Integer
    Dim Data(0 To 5) As Variant
    ' Initialize all the xdata value. Note that first data in the list should be
    ' application name and first datatype code should be 1001
    DataType(0) = 1001: Data(0) = "TRACK"
    DataType(1) = 1000: Data(1) = ComboBox3.Text 'ald name
    DataType(2) = 1000: Data(2) = ".xml" 'Xml name
    DataType(3) = 1040: Data(3) = 0# 'Chainage
    DataType(4) = 1000: Data(4) = ""  'Previous object handle
    DataType(5) = 1000: Data(5) = ""  'Next object handle


    Dim PrevHandle As String, NextHandle As String
    PrevHandle = ""
    NextHandle = ""
    
    Dim keywordList As String
    Dim Interval As Double
    Dim bits As Integer
    Dim Multiply As Integer
    Dim StrMultiply As String
    Dim bMultiply As Boolean
    
    bits = 128
    Multiply = GetSetting(appName:="AlignmentTools", Section:="ChainageMark", _
                       key:="Multiply", Default:="20")

    Interval = GetSetting(appName:="AlignmentTools", Section:="ChainageMark", _
                       key:="Interval", Default:="0.6")

    bMultiply = False
    StrMultiply = AL_T("txt.onlyASingleBlockWill")
    keywordList = AL_T("kw.iIntervalMMultiple")
    frmChainageMark.Hide
    Do
        On Error Resume Next
    
    ' Call InitializeUserInput to set up the keywords
repos:
        ThisDrawing.Utility.InitializeUserInput bits, AL_Keywords(keywordList)
        p1 = ThisDrawing.Utility.GetPoint(, vbLf & AL_T("prm.interval") & Format(Interval, "0.000") & AL_T("prm.count") & Format(Multiply, "0") & AL_T("txt.countUnit") & StrMultiply & AL_T("prm.pointIIntervalMMultiple"))
        
        If Err Then
             If AL_IsKeywordError() Then
             ' One of the keywords was entered
                 Dim inputString As String
                 Err.Clear
                 inputString = ThisDrawing.Utility.GetInput
                    Select Case (inputString)
                    Case "i", "I"
                        Interval = ThisDrawing.Utility.GetDistance(, vbLf & AL_T("prm.interval2"))
                        If Err Then Err.Clear
                        GoTo repos
                    Case "m", "M"
                        Multiply = ThisDrawing.Utility.GetInteger(vbLf & AL_T("prm.count2") & Format(Multiply, "0") & AL_T("prm.count3"))
                        If Err Then Err.Clear
                        bMultiply = True
                        StrMultiply = AL_T("txt.aboutToInsert") & Format(Multiply, "0") & AL_T("txt.blocks")
                        GoTo repos
                    Case Else
                        Exit Do
                    End Select
             Else
                 MsgBox "Error selecting the point: " & Err.Description
'                 Err.Clear
             End If
        Else
            If bMultiply Then
                Call ChainageOffset(p1(0), p1(1), ch, UnknowOffset)
                For a = 1 To Multiply
                    Call CalXYA(ch + Interval * a, 0, insertionPnt(0), insertionPnt(1), Azimuth)
                    insertionAng = WorksheetFunction.Radians(90 - Azimuth)
                    Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, ComboBox7.Text, 1, 1, 1, insertionAng)
                    Data(3) = ch + Interval * a
                    Data(4) = PrevHandle
                    Data(5) = NextHandle
                    anObj.SetXData DataType, Data
                    If PrevHandle <> "" Then
                        Set preObj = ThisDrawing.HandleToObject(PrevHandle)
                        preObj.GetXData "", xdataType, xdataValue
                        xdataValue(5) = anObj.Handle
                        preObj.SetXData xdataType, xdataValue
                    End If
                    PrevHandle = anObj.Handle
                Next
                bMultiply = False
                StrMultiply = AL_T("txt.onlyASingleBlockWill")
          Else
                'Call ChainageOffset(p1(0), p1(1), ch, UnknowOffset)
                ThisDrawing.SetVariable "USERR1", p2(0)
                ThisDrawing.SetVariable "USERR2", p2(1)
                ThisDrawing.SendCommand "(progn (setq pw (getpw (list (getvar 'USERR1)(getvar 'USERR2) 0.0))) " & _
                "(setvar 'USERR1 (car pw)) (setvar 'USERR2 (cadr pw)))" & vbCr
                ch = ThisDrawing.GetVariable("USERR1")
                UnknowOffset = ThisDrawing.GetVariable("USERR2")
                
                Call CalXYA(ch, UnknowOffset, insertionPnt(0), insertionPnt(1), Azimuth)
                insertionAng = WorksheetFunction.Radians(90 - Azimuth)
                Set anObj = ThisDrawing.ModelSpace.InsertBlock(p1, ComboBox7.Text, 1, 1, 1, insertionAng)
                Data(3) = ch + Interval
                Data(4) = PrevHandle
                Data(5) = NextHandle
                anObj.SetXData DataType, Data

            End If
        End If
    
    Loop Until Err <> 0
    
    SaveSetting "AlignmentTools", "ChainageMark", "Multiply", Multiply
    SaveSetting "AlignmentTools", "ChainageMark", "Interval", Interval

    frmChainageMark.show
End Sub

Private Sub CommandButton18_Click()
Me.Hide
    Dim ExcelObj As Excel.Application
    'Test If the Excel opened
    On Error GoTo EXCEL_Not_Open
        If GetObject(, "Excel.Application") = "Microsoft Excel" Then
            Set ExcelObj = GetObject(, "Excel.Application")
        End If
EXCEL_Not_Open:
        If Err = 429 Then
            MsgBox "Excel not Ready, please make it ready and try again"
            Exit Sub
        End If
        
        Dim Object As Object
        Dim PickedPoint As Variant
        
        ThisDrawing.Utility.GetEntity Object, PickedPoint, "Select an object"
        ExcelObj.ActiveCell.Offset(0, 0).Value = Object.Handle
        ExcelObj.ActiveCell.Offset(0, 1).Value = Object.Rotation
Me.show

End Sub

Private Sub CommandButton19_Click()
    Dim Object As Object
        Dim PickedPoint As Variant
        Dim p1(0 To 1) As Double
        Dim Azimuth As Double

    frmChainageMark.Hide
Again:
    On Error Resume Next
    
    ThisDrawing.Utility.GetEntity Object, PickedPoint, AL_T("prm.selectTheTextOrBlock")
    
    If Err <> 0 Then
        Exit Sub
    Else
        Call ChainageOffset(PickedPoint(0), PickedPoint(1), ch1, unoffset1)
        Call CalXYA(ch1, 0, p1(0), p1(1), Azimuth)
        Select Case (ComboBox4.ListIndex)
        Case 7 ' Depot 2
            Object.Rotation = WorksheetFunction.Radians(270 - Azimuth)
        Case 1 ' Style 2
            Object.Rotation = WorksheetFunction.Radians(90 - Azimuth)
        Case Else
        End Select
        
    End If
GoTo Again


End Sub

Private Sub CommandButton20_Click()
    Dim objList As String
    Dim keywordList As String
    Dim RLH(0 To 2) As String
    Dim AD(0 To 2) As String
    Dim insPt As Variant
    Dim insAng As Variant
    
    Dim xdataType As Variant
    Dim xdataValue As Variant
    Dim appName As String
    RLH(0) = AL_T("txt.leftSide")
    RLH(2) = AL_T("txt.rightSide")
    AD(0) = AL_T("txt.decreasing")
    AD(2) = AL_T("txt.increasing")
    
    objList = ""
    bits = 128  'Allow user to input "Enter"
    
    Block1 = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="Block1", Default:="D5")
    Block2 = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="Block2", Default:="DST5")
    LR = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="LR", Default:="-1")
    bIncrease = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="bIncrease", Default:="1")
    Interval = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="Interval", Default:="2.9")
    CurrentBlock = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="CurrentBlock", Default:="D5")
    bAlter = GetSetting(appName:="AlignmentTools", Section:="InsertBlock", _
                       key:="bAlter", Default:="True")
    keywordList = AL_T("kw.vViewsettingsSSelectald1") & _
                Block1 & " " & AL_T("txt.kSetcurrentblockto") & Block2 & AL_T("txt.nNoalternateYAlternateI") & CurrentBlock & AL_T("txt.uUndoXExit")
    frmChainageMark.Hide
        Do
            On Error Resume Next
repos:
        ThisDrawing.Utility.InitializeUserInput bits, AL_Keywords(keywordList)
        p1 = ThisDrawing.Utility.GetPoint(, AL_Prompt(vbLf & AL_T("prm.point2") & _
        AL_T("txt.vViewSettingsSSelect2") & Block1 & AL_T("txt.2ChangeBlock2") & Block2 & AL_T("txt.lLeftRRightA") & Block1 & _
        AL_T("txt.kSetCurrentBlockTo") & Block2 & AL_T("txt.nNoAlternateYAlternate2") & CurrentBlock & AL_T("txt.uUndoXExit2") & _
        AL_T("txt.enterToPlaceTheNext")))
        If Err Then
             If AL_IsKeywordError() Then
             ' One of the keywords was entered
                 Dim inputString As String
                 Err.Clear
                 inputString = ThisDrawing.Utility.GetInput
                    Select Case (inputString)
                    Case "i", "I"
                        Interval = ThisDrawing.Utility.GetDistance(, vbLf & AL_T("prm.interval2"))
                        If Err Then Err.Clear
                        GoTo repos
                    Case "v", "V"
                        ThisDrawing.Utility.Prompt vbLf & "*--------------------------*"
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.currentSettings")
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.1AlignmentFile") & ComboBox3.Text & AL_T("txt.period")
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.2Block1") & Block1 & AL_T("txt.semicolon") & AL_T("prm.block2") & Block2 & AL_T("txt.period")
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.3BlocksArePlacedOn") & RLH(LR + 1) & AL_T("txt.period")
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.4PlacingAlongTheAlignment") & AD(bIncrease + 1) & AL_T("prm.chainageDirection")
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.5BlockInterval") & Format(Interval, "0.000") & AL_T("prm.m")
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.6CurrentBlock") & CurrentBlock & AL_T("txt.period")
                        msgstr = AL_T("prm.currentSettings")
                        msgstr = msgstr + vbLf & AL_T("prm.1AlignmentFile") & ComboBox3.Text & AL_T("txt.period")
                        msgstr = msgstr + vbLf & AL_T("prm.2Block1") & Block1 & AL_T("txt.semicolon") & AL_T("prm.block2") & Block2 & AL_T("txt.period")
                        msgstr = msgstr + vbLf & AL_T("prm.3BlocksArePlacedOn") & RLH(LR + 1) & AL_T("txt.period")
                        msgstr = msgstr + vbLf & AL_T("prm.4PlacingAlongTheAlignment") & AD(bIncrease + 1) & AL_T("prm.chainageDirection")
                        msgstr = msgstr + vbLf & AL_T("prm.5BlockInterval") & Format(Interval, "0.000") & AL_T("prm.m")
                        msgstr = msgstr + vbLf & AL_T("prm.6CurrentBlock") & CurrentBlock & AL_T("txt.period")
                        If bAlter Then
                            ThisDrawing.Utility.Prompt vbLf & AL_T("prm.7BlocksAlternate")
                            msgstr = msgstr + vbLf & AL_T("prm.7BlocksAlternate")
                        Else
                            ThisDrawing.Utility.Prompt vbLf & AL_T("prm.7BlocksDoNotAlternate")
                            msgstr = msgstr + vbLf & AL_T("prm.7BlocksDoNotAlternate")
                        End If
                            ThisDrawing.Utility.Prompt vbLf & AL_T("prm.8FastenerSpacingRuleIn") & ComboRoute.Value & AL_T("prm.text")
                        msgstr = msgstr + vbLf & AL_T("prm.8FastenerSpacingRuleIn") & ComboRoute.Value & AL_T("prm.text")
                        ThisDrawing.Utility.Prompt vbLf & "*--------------------------*"
                        MsgBox msgstr, , AL_T("msg.insertBlocksAlongAlignment")
                        GoTo repos
                   
                    Case "1"
                        Block1 = ThisDrawing.Utility.GetString(0, vbLf & AL_T("prm.blockName"))
                    Case "2"
                        Block2 = ThisDrawing.Utility.GetString(0, vbLf & AL_T("prm.blockName"))
                    Case "l", "L"
                        LR = -1
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blocksArePlacedOnThe") & RLH(LR + 1)
                    Case "r", "R"
                        LR = 1
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blocksArePlacedOnThe") & RLH(LR + 1)
                    Case "a", "A"
                        bIncrease = 1
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.placingAlongTheAlignmentIn") & AD(bIncrease + 1) & AL_T("prm.chainageDirection2")
                    Case "d", "D"
                        bIncrease = -1
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.placingAlongTheAlignmentIn") & AD(bIncrease + 1) & AL_T("prm.chainageDirection2")
                    Case "j", "J"
                        CurrentBlock = Block1
                    Case "k", "K"
                        CurrentBlock = Block2
                    Case "n", "N"
                        bAlter = False
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blocksDoNotAlternate")
                    Case "y", "Y"
                        bAlter = True
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blocksAlternate")
                    Case "s", "S"
                        Me.show
                    Case "t", "T"
'                        Set xls = GetObject(, "Excel.Application")
                        Chstart = ch
                        p2 = ThisDrawing.Utility.GetPoint(, vbLf & AL_T("prm.point3"))
                        Call ChainageOffset(p2(0), p2(1), Chend, UnknowOffset)
                        Do
                            Interval = GetSpacing(ch) / 1000#
                            BlkColor = GetColor(Interval * 1000)
                            Call CalXYA(ch + Interval * bIncrease, 0, insertionPnt(0), insertionPnt(1), Azimuth)
                            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 90 * (-LR + 1))
                            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, CurrentBlock, 1, 1, 1, insertionAng)
                            anObj.color = BlkColor
                            Call addTrackData(anObj, ch + Interval * bIncrease, insertionPnt)
                            If bAlter Then
                                If (CurrentBlock = Block1) Then
                                    CurrentBlock = Block2
                                Else
                                    CurrentBlock = Block1
                                End If
                            End If
                            ch = ch + Interval * bIncrease
                            objList = objList + AddPreFix(anObj.Handle)
                            ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blockPlacedAtChainage") & Format(ch, "0+000.000") & _
                            AL_T("txt.periodHandle") & AddPreFix(anObj.Handle) & AL_T("txt.interval") & Format(Interval * 1000, "0mm")
                            
'                            xls.ActiveCell.Offset(0, 0).Value = ch
'                            xls.ActiveCell.Offset(0, 1).Value = Interval * 1000
'                            xls.ActiveCell.Offset(1, 0).Activate
                        Loop Until (ch - Interval * bIncrease - Chstart) * (Chend - Interval * bIncrease - ch) < 0
                    Case "c", "C"
                        Set sset = ThisDrawing.SelectionSets.Add("BasePlates1")
                        ThisDrawing.Utility.Prompt (Chr(13) & AL_T("prm.selectAnObject"))
                        sset.SelectOnScreen
                        For a = 0 To sset.Count - 1
                            insPt = sset.Item(a).InsertionPoint
                            insAng = sset.Item(a).Rotation
                            sset.Item(a).GetXData appName, xdataType, xdataValue
                            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insPt, CurrentBlock, 1, 1, 1, insAng)
                            anObj.color = sset.Item(a).color
                            Call addTrackData(anObj, xdataValue(3), insertionPnt)
                            ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blockPlacedAtChainage") & Format(xdataValue(3), "0+000.000") & _
                            AL_T("txt.periodHandle") & AddPreFix(anObj.Handle) & AL_T("txt.period")
                        Next
                            sset.Erase
                            sset.Delete
                    Case "e", "E"
                        Dim BeginCh As Double
                        Dim Endch As Double
                        Set sset = ThisDrawing.SelectionSets.Add("BasePlates1")
                        ThisDrawing.Utility.Prompt (Chr(13) & AL_T("prm.selectTheObjectsInOrder"))
                        sset.SelectOnScreen
                        
                        insPt = sset.Item(0).InsertionPoint
                        Call ChainageOffset(insPt(0), insPt(1), ch, UnknowOffset)
                        BeginCh = ch
                        Endch = ch
                        For Each bp In sset
                            insPt = bp.InsertionPoint
                            Call ChainageOffset(insPt(0), insPt(1), ch, UnknowOffset)
                            If ch > Endch Then Endch = ch
                            If ch < BeginCh Then BeginCh = ch
                        Next
                        
                        Interval = (Endch - BeginCh) / (sset.Count - 1)
                        BlkColor = GetColor(Interval * 1000)
                        ch = BeginCh
                        For a = 1 To sset.Count - 2
                            ch = ch + Interval
                            Call CalXYA(ch, 0, insertionPnt(0), insertionPnt(1), Azimuth)
                            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 90 * (-LR + 1))
                            sset.Item(a).InsertionPoint = insertionPnt
                            sset.Item(a).Rotation = insertionAng
                            sset.Item(a).color = BlkColor
                            ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blockPlacedAtChainage") & Format(ch, "0+000.000") & _
                            AL_T("txt.periodHandle") & AddPreFix(sset.Item(a).Handle) & AL_T("txt.interval") & Format(Interval * 1000, "0mm")
                            Call addTrackData(sset.Item(a), ch, insertionPnt)
                        Next
                        
                         ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blockPlacedAtChainage") & Format(BeginCh, "0+000.000") & _
                        "-->" & Format(Endch, "0+000.000") & " " & Format(sset.Count - 1, "0") & "@" & _
                        Format(Interval * 1000, "0mm")
                       
                        sset.Delete
                    Case "u", "U"
                        Dim tempObj As AcadObject
                        
                        HandleStr = Right(objList, 6)
                        Set anObj = ThisDrawing.HandleToObject(HandleStr)
                        anObj.Delete
                        If bAlter Then
                            If (CurrentBlock = Block1) Then
                                CurrentBlock = Block2
                            Else
                                CurrentBlock = Block1
                            End If
                        End If
                        ch = ch - Interval * bIncrease
                        objList = Left(objList, Len(objList) - 6)
                    Case ""
                        Call CalXYA(ch + Interval * bIncrease, 0, insertionPnt(0), insertionPnt(1), Azimuth)
                        insertionAng = WorksheetFunction.Radians(90 - Azimuth + 90 * (-LR + 1))
                        Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, CurrentBlock, 1, 1, 1, insertionAng)
                        Call addTrackData(anObj, ch + Interval * bIncrease, insertionPnt)
                        If bAlter Then
                            If (CurrentBlock = Block1) Then
                                CurrentBlock = Block2
                            Else
                                CurrentBlock = Block1
                            End If
                        End If
                        ch = ch + Interval * bIncrease
                        objList = objList + AddPreFix(anObj.Handle)
                        ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blockPlacedAtChainage") & Format(ch, "0+000.000") & AL_T("txt.periodHandle") & AddPreFix(anObj.Handle)
                    Case "x", "X"
                        Exit Do
                    End Select
             Else
                 MsgBox "Error selecting the point: " & Err.Description
'                 Err.Clear
             End If
        Else
            Call ChainageOffset(p1(0), p1(1), ch, UnknowOffset)
            Call CalXYA(ch + Interval * bIncrease, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 90 * (-LR + 1))
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, CurrentBlock, 1, 1, 1, insertionAng)
            Call addTrackData(anObj, ch + Interval * bIncrease, insertionPnt)
            If bAlter Then
                If (CurrentBlock = Block1) Then
                    CurrentBlock = Block2
                Else
                    CurrentBlock = Block1
                End If
            End If
            ch = ch + Interval * bIncrease
            objList = objList + anObj.Handle
            ThisDrawing.Utility.Prompt vbLf & AL_T("prm.blockPlacedAtChainage") & Format(ch, "0+000.000") & AL_T("txt.period")
       End If
        
        Loop
        
    SaveSetting "AlignmentTools", "InsertBlock", "Block1", Block1
    SaveSetting "AlignmentTools", "InsertBlock", "Block2", Block2
    SaveSetting "AlignmentTools", "InsertBlock", "LR", LR
    SaveSetting "AlignmentTools", "InsertBlock", "bIncrease", bIncrease
    SaveSetting "AlignmentTools", "InsertBlock", "Interval", Interval
    SaveSetting "AlignmentTools", "InsertBlock", "CurrentBlock", CurrentBlock
    SaveSetting "AlignmentTools", "InsertBlock", "bAlter", bAlter
    Unload Me
'    frmChainageMark.show
End Sub


Private Sub CommandButton21_Click()
    Dim Object As Object
    Dim PickedPoint As Variant
    Dim p1(0 To 1) As Double
    Dim Azimuth As Double
    Dim attribs As Variant
    Dim p2 As Variant

    frmChainageMark.Hide
Again:
    On Error Resume Next
    
    ThisDrawing.Utility.GetEntity Object, PickedPoint, AL_T("prm.selectTheBlockToUpdate")
    p2 = Object.InsertionPoint
    If Err <> 0 Then
        Unload Me
        Exit Sub
    Else
        'Call ChainageOffset(p2(0), p2(1), ch1, unoffset1)
        ThisDrawing.SetVariable "USERR1", p2(0)
        ThisDrawing.SetVariable "USERR2", p2(1)
        ThisDrawing.SendCommand "(progn (setq pw (getpw (list (getvar 'USERR1)(getvar 'USERR2) 0.0))) " & _
        "(setvar 'USERR1 (car pw)) (setvar 'USERR2 (cadr pw)))" & vbCr
        ch1 = ThisDrawing.GetVariable("USERR1")
        unoffset1 = ThisDrawing.GetVariable("USERR2")

        Call CalXYA(ch1, 0, p1(0), p1(1), Azimuth)
        
        Call addXdata(Object, ch1)
        attribs = Object.GetAttributes
        For Each att In attribs
            Select Case (LCase(att.TagString))
            Case LCase("Offset")
                att.TextString = Format(unoffset1, "0.000")
            Case LCase("LocalChainage")
                att.TextString = Format(ch1, "0+000.000")
            Case LCase("ContinuousChainage")
                att.TextString = Format(getContinuousChainage(ch1), "0K+000.000")
            Case LCase("ContinousChainageK")
                att.TextString = Format(Int(getContinuousChainage(ch1) / 1000), "0")
            Case LCase("ContinousChainageH")
                att.TextString = Right(Format(getContinuousChainage(ch1), "0K+000"), 3)
            Case LCase("Spacing")
                att.TextString = GetSpacing(ch1)
            Case LCase("Elevation")
                att.TextString = Format(getElevation(ch1), "0.000")
            Case LCase("Northing")
                att.TextString = Format(p1(1), "0.00000")
            Case LCase("Easting")
                att.TextString = Format(p1(0), "0.00000")
            Case LCase("GaugeWidenning")
                att.TextString = Format(getGaugeWidenning(ch1, False), "0mm")
            Case LCase("AppliedCant")
                att.TextString = Format(getAppliedCant(ch1, False), "0")
            Case LCase("CantRange")
                att.TextString = getCantRange(ch1)
            Case LCase("Radius")
                att.TextString = Format(SNMgetRadius(ch1), "0.000")
            Case LCase("PT")
                att.TextString = getPT(ch1)
            Case LCase("Length")
                att.TextString = Format(getLength(ch1), "0.000")
            Case LCase("S1")
                att.TextString = Format(getS1(ch1), "0.000")
                If att.TextString = "0.000" Then att.TextString = "L"
            Case LCase("S2")
                att.TextString = Format(getS2(ch1), "0.000")
                If att.TextString = "0.000" Then att.TextString = "L"
            Case Else
            End Select
        Next
    End If
GoTo Again

End Sub

Private Sub addTrackData(Object, ch1, p1)
        Call addXdata(Object, ch1)
        attribs = Object.GetAttributes
        For Each att In attribs
            Select Case (LCase(att.TagString))
            Case LCase("LocalChainage")
                att.TextString = Format(ch1, "0+000.000")
            Case LCase("ContinuousChainage")
                att.TextString = Format(getContinuousChainage(ch1), "0K+000.000")
            Case LCase("ContinousChainageK")
                att.TextString = Format(Int(getContinuousChainage(ch1) / 1000), "0")
            Case LCase("ContinousChainageH")
                att.TextString = Right(Format(getContinuousChainage(ch1), "0K+000"), 3)
            Case LCase("Spacing")
                att.TextString = GetSpacing(ch1)
            Case LCase("Elevation")
                att.TextString = Format(getElevation(ch1), "0.000")
            Case LCase("Northing")
                att.TextString = Format(p1(1), "0.00000")
            Case LCase("Easting")
                att.TextString = Format(p1(0), "0.00000")
            Case LCase("GaugeWidenning")
                att.TextString = Format(getGaugeWidenning(ch1, False), "0mm")
            Case LCase("AppliedCant")
                att.TextString = Format(getAppliedCant(ch1, False), "0")
            Case LCase("CantRange")
                att.TextString = getCantRange(ch1)
            Case LCase("Radius")
                att.TextString = Format(getRadius(ch1, False), "0.000")
            Case LCase("PT")
                att.TextString = getPT(ch1)
            Case LCase("Length")
                att.TextString = Format(getLength(ch1), "0.000")
            Case LCase("S1")
                att.TextString = Format(getS1(ch1), "0.000")
                If att.TextString = "0.000" Then att.TextString = "L"
            Case LCase("S2")
                att.TextString = Format(getS2(ch1), "0.000")
                If att.TextString = "0.000" Then att.TextString = "L"
            Case Else
            End Select
        Next
End Sub

Private Sub addXdata(anObj, ch1)
    Dim xdataType As Variant
    Dim xdataValue As Variant
    Dim DataType(0 To 5) As Integer
    Dim Data(0 To 5) As Variant
    ' Initialize all the xdata value. Note that first data in the list should be
    ' application name and first datatype code should be 1001
    DataType(0) = 1001: Data(0) = "TRACK"
    DataType(1) = 1000: Data(1) = ComboBox3.Text 'ald name
    DataType(2) = 1000: Data(2) = ComboBox6.Text 'ald name
    DataType(3) = 1040: Data(3) = ch1 'Chainage
    DataType(4) = 1000: Data(4) = ""  'Previous object handle
    DataType(5) = 1000: Data(5) = ""  'Next object handle
    anObj.SetXData DataType, Data
End Sub

Private Function getPT(ch1)
    For a = 1 To HAQuantity
'        If Val(Ha(a).Chainage) > ch1 Then
'            CurrentIndex = a - 1
'            Exit For
'        ElseIf Val(Ha(a).Chainage) = ch1 Then
'            CurrentIndex = a
'            Exit For
'        End If
    If (Abs(Val(Ha(a).Chainage) - ch1) < 15) Then
        CurrentIndex = a
        Exit For
    End If
    Next
    getPT = Ha(CurrentIndex).TSC
End Function

Private Function getLength(ch1)
    For a = 1 To HAQuantity
        If (Abs(Val(Ha(a).Chainage) - ch1) < 15) Then
            CurrentIndex = a
            Exit For
        End If
    Next
    Select Case (Ha(CurrentIndex).TSC)
    Case "ST", "CS"
        ret = Ha(CurrentIndex - 1).length
    Case Else
        ret = Ha(CurrentIndex).length
    End Select
    getLength = ret
End Function

Private Function getCantRange(ch1) As String
    For a = 1 To HAQuantity
        If (Abs(Val(Ha(a).Chainage) - ch1) < 15) Then
            CurrentIndex = a
            Exit For
        End If
    Next
    Select Case (Ha(CurrentIndex).TSC)
    Case "TS"
        ret = "0~" & Ha(CurrentIndex + 1).Cant
    Case "ST"
        ret = Ha(CurrentIndex - 2).Cant & "~0"
    Case "SS"
        ret = Ha(CurrentIndex - 2).Cant & "~0~" & Ha(CurrentIndex + 1).Cant
    Case "SC", "TC"
        ret = Ha(CurrentIndex).Cant
    Case "CS", "CT"
        ret = Ha(CurrentIndex - 1).Cant
    Case Else
        ret = ""
    End Select
    getCantRange = ret
End Function



Private Function getContinuousChainage(ch1)
    If Ha(0).ContinuousChainage < Ha(1).ContinuousChainage Then
        getContinuousChainage = ch1 - Ha(0).Chainage + Ha(0).ContinuousChainage 'Use continuous chainage
    Else
        getContinuousChainage = Ha(0).ContinuousChainage - (ch1 - Ha(0).Chainage) 'Use continuous chainage
    End If
End Function

Private Function GetSpacing(ch1)
'Only Halfsine and Clothoid are supported; other curves are calculated with the Clothoid formula for now
    For a = 1 To HAQuantity
        If Val(Ha(a).Chainage) > ch1 Then
            CurrentIndex = a - 1
            Exit For
        ElseIf Val(Ha(a).Chainage) = ch1 Then
            CurrentIndex = a
            Exit For
        End If
    Next
'    MsgBox HA(CurrentIndex).CircularCurveNo
    Select Case Ha(CurrentIndex).TSC
    Case "TT", "CT", "ST"
        RV = "INFINITY"
        If CurrentIndex + 1 <= HAQuantity Then
            If (Ha(CurrentIndex + 1).TSC = "TC") And ((Val(Ha(CurrentIndex + 1).Chainage) - ch1) <= PreDistance) _
            And ((Val(Ha(CurrentIndex + 1).Chainage) - ch1) > 0) Then 'Starts 15 m before TC
               RV = Ha(CurrentIndex + 1).RadiusCurveType
            End If
        End If
        If CurrentIndex - 1 > 0 Then
            If (Ha(CurrentIndex).TSC = "CT") And ((ch1 - Ha(CurrentIndex).Chainage) <= PreDistance) And _
            ((ch1 - Ha(CurrentIndex).Chainage) > 0) Then  'Within 15 m after TC
               RV = Ha(CurrentIndex - 1).RadiusCurveType
            End If
        End If

    Case "TS", "SS"
        RV = SpiralRadius(Trim(Ha(CurrentIndex).RadiusCurveType), ch1 - Val(Ha(CurrentIndex).Chainage), Val(Ha(CurrentIndex + 1).RadiusCurveType), Val(Ha(CurrentIndex).length))
    Case "SC", "CC", "TC"
            RV = Ha(CurrentIndex).RadiusCurveType
    Case "CS"
                If Ha(CurrentIndex + 1).TSC = "SC" Then
            Asta = Ha(CurrentIndex).Chainage
            Psta = ch1
            R1 = Ha(CurrentIndex - 1).RadiusCurveType * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
            R2 = Ha(CurrentIndex + 1).RadiusCurveType * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
            LE = Ha(CurrentIndex).length
            RV = _
                Abs(Er(Asta, LE, R1, R2, Psta, Trim(Ha(CurrentIndex).RadiusCurveType)))
        Else
            RV = _
                SpiralRadius(Trim(Ha(CurrentIndex).RadiusCurveType), Val(Ha(CurrentIndex + 1).Chainage) - ch1, Val(Ha(CurrentIndex - 1).RadiusCurveType), Val(Ha(CurrentIndex).length))
        End If
    Case Else
    End Select
    
'    If RV = "INFINITY" Or RV >= 840 Then
'        getSpacing = 750
'    End If
'    If RV < 840 And RV >= 200 Then
'        getSpacing = 675
'    End If
'    If RV < 200 Then
'        getSpacing = 600
'    End If
    
    If RV = "INFINITY" Then
        RV1 = 999999
    Else
        RV1 = Val(RV)
    End If
    
    GetSpacing = GetSpacing1(RV1)

End Function

Function GetSpacing1(R)
a = 0
For i = 1 To ruleItemQuantity
    
    a = a + Abs(compare(R, RuleArray(i, 2), RuleArray(i, 1)) And compare(R, RuleArray(i, 3), RuleArray(i, 4))) * RuleArray(i, 5)
    
Next
GetSpacing1 = a
End Function

Function compare(R, GL, Radius) As Boolean
    Select Case (GL)
        Case 0
            compare = True
        Case 60
            compare = (R < Radius)
        Case 62
            compare = (Radius > R)
        Case 8804
            compare = (Radius <= R)
        Case 8805
            compare = (R >= Radius)
    End Select

End Function


Private Function GetColor(Interval)
    If Interval >= 750 Then
        GetColor = acRed
    End If
    If Interval < 750 And Interval >= 675 Then
        GetColor = acGreen
    End If
    If Interval < 675 And Interval >= 525 Then
        GetColor = acBlue
    End If
    If Interval < 525 Then
        GetColor = acCyan
    End If
End Function

Private Function getElevation(ch1)
        For a = 0 To VAQuantity
            If Val(VA(a).Chainage) > ch1 Then
                CurrentVAIndex = a - 1
                Exit For
            ElseIf Val(VA(a).Chainage) = ch1 Then
                CurrentVAIndex = a
                Exit For
            End If
        Next
    If IsNumeric(VA(CurrentVAIndex).eli) Then
            'SYVL(ASTA, S1, S2, ELI, LVC, PSTA)
            getElevation = SYVL(Val(VA(CurrentVAIndex - 1).Chainage), _
                        Val(VA(CurrentVAIndex - 1).Grade), _
                        Val(VA(CurrentVAIndex + 1).Grade), _
                        Val(VA(CurrentVAIndex).eli), _
                        Val(VA(CurrentVAIndex).LVC), _
                        ch1 _
                        )
    Else
        If IsNumeric(VA(CurrentVAIndex + 1).eli) Then
            'syvl
            getElevation = SYVL(Val(VA(CurrentVAIndex).Chainage), _
                        Val(VA(CurrentVAIndex).Grade), _
                        Val(VA(CurrentVAIndex + 2).Grade), _
                        Val(VA(CurrentVAIndex + 1).eli), _
                        Val(VA(CurrentVAIndex + 1).LVC), _
                        ch1 _
                        )
        Else
            'TVL(ASTA, S, ELI, PSTA)
            getElevation = TVL(Val(VA(CurrentVAIndex).Chainage), _
                        Val(VA(CurrentVAIndex).Grade), _
                        Val(VA(CurrentVAIndex).Elevation), _
                        ch1 _
                        )
        End If
    End If
End Function

Private Function getS1(ch1)
    For a = 0 To VAQuantity
        If Val(VA(a).Chainage) > ch1 Then
            CurrentVAIndex = a - 1
            Exit For
        ElseIf Val(VA(a).Chainage) = ch1 Then
            CurrentVAIndex = a
            Exit For
        End If
    Next
    getS1 = VA(CurrentVAIndex - 1).Grade
End Function

Private Function getS2(ch1)
    For a = 0 To VAQuantity
        If Val(VA(a).Chainage) > ch1 Then
            CurrentVAIndex = a - 1
            Exit For
        ElseIf Val(VA(a).Chainage) = ch1 Then
            CurrentVAIndex = a
            Exit For
        End If
    Next
    getS2 = VA(CurrentVAIndex + 2).Grade
End Function


Private Function getGaugeWidenning(ch1, SingOn)
            For a = 1 To HAQuantity
                If Val(Ha(a).Chainage) > ch1 Then
                    CurrentIndex = a - 1
                    Exit For
                ElseIf Val(Ha(a).Chainage) = ch1 Then
                    CurrentIndex = a
                    Exit For
                End If
            Next
    Select Case Ha(CurrentIndex).TSC
    Case "TT", "CT", "ST"
        TheGauge = 0
        If CurrentIndex + 1 <= HAQuantity Then
            If (Ha(CurrentIndex + 1).TSC = "TC") And ((Val(Ha(CurrentIndex + 1).Chainage) - ch1) <= 5) _
            And ((Val(Ha(CurrentIndex + 1).Chainage) - ch1) > 0) Then 'Gradual change starts 5 m before TC
                GuageWidenning = Ha(CurrentIndex + 1).GaugeWidenning
               TheGauge = _
                 GuageWidenning / 5 * (5 - Ha(CurrentIndex + 1).Chainage + ch1)
            End If
        End If
            If (Ha(CurrentIndex).TSC = "CT") And ((ch1 - Ha(CurrentIndex).Chainage) <= 5) And _
            ((ch1 - Ha(CurrentIndex).Chainage) > 0) Then  'Gradual change within 5 m after TC
             GuageWidenning = Ha(CurrentIndex - 1).GaugeWidenning
               TheGauge = _
                 GuageWidenning / 5 * (5 + Ha(CurrentIndex).Chainage - ch1)
            End If
            If SingOn Then TheGauge = TheGauge * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case "TS", "SS"
            GuageWidenning = Ha(CurrentIndex + 1).GaugeWidenning
            TheGauge = _
                GuageWidenning / Ha(CurrentIndex).length * (ch1 - Ha(CurrentIndex).Chainage)
            If SingOn Then TheGauge = TheGauge * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case "SC", "CC", "TC"
            GuageWidenning = Ha(CurrentIndex).GaugeWidenning
            TheGauge = GuageWidenning
            If SingOn Then TheGauge = TheGauge * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case "CS"
            GuageWidenning = Ha(CurrentIndex - 1).GaugeWidenning
            TheGauge = _
                GuageWidenning / Ha(CurrentIndex).length * (Ha(CurrentIndex + 1).Chainage - ch1)
            If SingOn Then TheGauge = TheGauge * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case Else
    End Select
        getGaugeWidenning = TheGauge
End Function

Private Function SNMgetRadius(ch1)
    For a = 1 To HAQuantity
        If (Abs(Val(Ha(a).Chainage) - ch1) < 15) Then
            CurrentIndex = a
            Exit For
        End If
    Next
    Select Case (Ha(CurrentIndex).TSC)
    Case "ST", "CS"
        ret = Ha(CurrentIndex - 1).RadiusCurveType
    Case Else
        ret = Ha(CurrentIndex).RadiusCurveType
    End Select
SNMgetRadius = ret
End Function


Private Function getRadius(ch1, SingOn)
'Only Halfsine and Clothoid are supported; other curves are calculated with the Clothoid formula for now
    SingOn = False
            For a = 1 To HAQuantity
                If Val(Ha(a).Chainage) > ch1 Then
                    CurrentIndex = a - 1
                    Exit For
                ElseIf Val(Ha(a).Chainage) = ch1 Then
                    CurrentIndex = a
                    Exit For
                End If
            Next
'    MsgBox HA(CurrentIndex).CircularCurveNo
    Select Case Ha(CurrentIndex).TSC
    Case "TT", "CT", "ST"
        TheRadius = "INFINITY"
    Case "TS", "SS"
        TheRadius = SpiralRadius(Trim(Ha(CurrentIndex).RadiusCurveType), ch1 - Val(Ha(CurrentIndex).Chainage), Val(Ha(CurrentIndex + 1).RadiusCurveType), Val(Ha(CurrentIndex).length))
            If SingOn Then TheRadius = TheRadius * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case "SC", "CC", "TC"
            TheRadius = Ha(CurrentIndex).RadiusCurveType
            If SingOn Then TheRadius = TheRadius * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case "CS"
                If Ha(CurrentIndex + 1).TSC = "SC" Then
            Asta = Ha(CurrentIndex).Chainage
            Psta = ch1
            R1 = Ha(CurrentIndex - 1).RadiusCurveType * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
            R2 = Ha(CurrentIndex + 1).RadiusCurveType * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
            LE = Ha(CurrentIndex).length
            TheRadius = _
                Abs(Er(Asta, LE, R1, R2, Psta, Trim(Ha(CurrentIndex).RadiusCurveType)))
        Else
            TheRadius = _
                SpiralRadius(Trim(Ha(CurrentIndex).RadiusCurveType), Val(Ha(CurrentIndex + 1).Chainage) - ch1, Val(Ha(CurrentIndex - 1).RadiusCurveType), Val(Ha(CurrentIndex).length))
        End If
            If SingOn Then TheRadius = TheRadius * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case Else
    End Select
    getRadius = TheRadius
End Function

Private Function getAppliedCant(ch1, SingOn)
            For a = 1 To HAQuantity
                If Val(Ha(a).Chainage) > ch1 Then
                    CurrentIndex = a - 1
                    Exit For
                ElseIf Val(Ha(a).Chainage) = ch1 Then
                    CurrentIndex = a
                    Exit For
                End If
            Next
'    MsgBox HA(CurrentIndex).CircularCurveNo
    Select Case Ha(CurrentIndex).TSC
    Case "TT", "CT", "ST" 'Per the planning manual, the cant transition before/after TC or after/before CT can follow three cases; the code below is not finished and will be written if actually needed.
        TheCant = 0
        If CurrentIndex + 1 <= HAQuantity Then
            If (Ha(CurrentIndex + 1).TSC = "TC") And ((Val(Ha(CurrentIndex + 1).Chainage) - ch1) <= 25) _
            And ((Val(Ha(CurrentIndex + 1).Chainage) - ch1) > 0) Then 'Cant transition starts 25 m before TC
                cantvalue = Ha(CurrentIndex + 1).Cant
               TheCant = _
                 cantvalue / 25 * (25 - Ha(CurrentIndex + 1).Chainage + ch1)
'            Else
            End If
        End If
            If (Ha(CurrentIndex).TSC = "CT") And ((ch1 - Ha(CurrentIndex).Chainage) <= 25) And _
            ((ch1 - Ha(CurrentIndex).Chainage) > 0) Then 'Cant transition within 25 m after TC
             cantvalue = Ha(CurrentIndex - 1).Cant
               TheCant = _
                 cantvalue / 25 * (25 + Ha(CurrentIndex).Chainage - ch1)
'            Else
'                TheCant = 0
            End If
            If SingOn Then TheCant = TheCant * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case "TS", "SS"
            cantvalue = Ha(CurrentIndex + 1).Cant
            If Ha(CurrentIndex + 1).RadiusCurveType = "HALFSINE" Then
                TheCant = _
                    cantvalue / 2 * (1 - Cos((ch1 - Ha(CurrentIndex).Chainage) / Ha(CurrentIndex).length * WorksheetFunction.PI()))
            Else
                TheCant = _
                    cantvalue / Ha(CurrentIndex).length * (ch1 - Ha(CurrentIndex).Chainage)
            End If
            If SingOn Then TheCant = TheCant * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case "SC", "CC", "TC"
            cantvalue = Ha(CurrentIndex).Cant
            TheCant = cantvalue
            If SingOn Then TheCant = TheCant * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case "CS"
            cantvalue = Ha(CurrentIndex - 1).Cant
            If Ha(CurrentIndex + 1).RadiusCurveType = "HALFSINE" Then
                TheCant = _
                    cantvalue / 2 * (1 - Cos((Ha(CurrentIndex + 1).Chainage - ch1) / Ha(CurrentIndex).length * WorksheetFunction.PI()))
            Else
                TheCant = _
                    cantvalue / Ha(CurrentIndex).length * (Ha(CurrentIndex + 1).Chainage - ch1)
            End If
            If SingOn Then TheCant = TheCant * LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
    Case Else
    End Select
    getAppliedCant = TheCant
End Function

Private Sub CommandButton22_Click()
    Dim Object As Object
    Dim objCollection(0 To 0) As Object

    Dim PickedPoint As Variant
    frmChainageMark.Hide
    Dim retObjects As Variant
    p1 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.copyTo"))
    Angle = ThisDrawing.Utility.GetReal(AL_T("prm.rotationAngle"))
    d = ThisDrawing.Utility.GetDistance(p1, NL & AL_T("prm.interval3"))
Again:
    On Error Resume Next
    
    ThisDrawing.Utility.GetEntity Object, PickedPoint, AL_T("prm.selectTheBlockToUpdate")
    If Err <> 0 Then
        Unload Me
        Exit Sub
    Else
        Set objCollection(0) = Object
        retObjects = ThisDrawing.CopyObjects(objCollection)
        For Each element In retObjects
            element.InsertionPoint = p1
            element.Rotation = WorksheetFunction.Radians(Angle)
            p1(0) = p1(0) + d
        Next
    End If
    GoTo Again
Unload Me
End Sub

Private Sub CommandButton23_Click()
    frmChainageMark.Hide
    Call Ch10_ViewXData
End Sub

Private Sub CommandButton24_Click()
    hObj = hOffsetCurve(91, 120, 1.2)
    hObj = hOffsetCurve(91, 120, -1.2)
    Unload Me
End Sub

Function hOffsetCurve(StartCh As Double, Endch As Double, Offset As Double) As String
    Dim bulge(0 To 1, 1 To 500) As Double
    Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\pt.txt") For Output As #2
    curveno = 0
    ptCount = 0
    For CurrentIndex = 0 To HAQuantity - 1
    Select Case Ha(CurrentIndex).TSC
    Case "TT", "CT", "ST" 'Draw a line
        astaa = Val(Ha(CurrentIndex).Chainage)
        pstaa = Val(Ha(CurrentIndex + 1).Chainage)
        lss = Val(Ha(CurrentIndex).length)
        xx = Val(Ha(CurrentIndex).NE.Easting)
        yy = Val(Ha(CurrentIndex).NE.Northing)
        Amz1 = caldms(Ha(CurrentIndex).Azimuth)
        If StartCh >= astaa And StartCh <= pstaa Then
            Print #2, tx(xx, yy, Amz1, astaa, StartCh, Offset)
            Print #2, ty(xx, yy, Amz1, astaa, StartCh, Offset)
            ptCount = ptCount + 1
        End If
        If Endch >= astaa And Endch <= pstaa Then
            Print #2, tx(xx, yy, Amz1, astaa, Endch, Offset)
            Print #2, ty(xx, yy, Amz1, astaa, Endch, Offset)
            ptCount = ptCount + 1
        End If
        If Endch = pstaa Then
            Print #2, tx(xx, yy, Amz1, astaa, pstaa, Offset)
            Print #2, ty(xx, yy, Amz1, astaa, pstaa, Offset)
            ptCount = ptCount + 1
        End If
    Case "TS", "SS"
        astaa = Val(Ha(CurrentIndex).Chainage)
        pstaa = Val(Ha(CurrentIndex + 1).Chainage)
        lss = Val(Ha(CurrentIndex).length)
        xx = Val(Ha(CurrentIndex).NE.Easting)
        yy = Val(Ha(CurrentIndex).NE.Northing)
        bHead = False
        bTail = False
        If StartCh >= astaa And StartCh <= pstaa Then
            dStart = StartCh
            bHead = True
        End If
        If Endch >= astaa And Endch <= pstaa Then
            dEnd = Endch
            bTail = True
        End If
        If Endch >= pstaa Then
            dEnd = pstaa
            bTail = True
        End If
        
        If astaa >= StartCh And astaa <= Endch Then
            dStart = astaa
            bHead = True
        End If


        If bHead And bTail Then
            amzz = caldms(Ha(CurrentIndex).Azimuth)
            RR = -Val(Ha(CurrentIndex + 1).RadiusCurveType) _
                    * LeftRightByAzimuth(caldms(Ha(CurrentIndex + 1).Azimuth), caldms(Ha(CurrentIndex).Azimuth))
            ptno = Int(dEnd - dStart) + 1
            Interval = (dEnd - dStart) / (ptno - 1)
            For a = 0 To ptno - 1
                    Print #2, sx(xx, yy, astaa, dStart + a * Interval, RR, lss, Offset, amzz, Ha(CurrentIndex).RadiusCurveType)
                    Print #2, sy(xx, yy, astaa, dStart + a * Interval, RR, lss, Offset, amzz, Ha(CurrentIndex).RadiusCurveType)
                    ptCount = ptCount + 1
            Next
        End If
    Case "SC", "CC", "TC"
        astaa = Val(Ha(CurrentIndex).Chainage)
        pstaa = Val(Ha(CurrentIndex + 1).Chainage)
        lss = Val(Ha(CurrentIndex).length)
        xx = Val(Ha(CurrentIndex).NE.Easting)
        yy = Val(Ha(CurrentIndex).NE.Northing)
        alfaa1 = caldms(Ha(CurrentIndex).Azimuth)
        judg = LeftRightByAzimuth(caldms(Ha(CurrentIndex + 1).Azimuth), caldms(Ha(CurrentIndex).Azimuth))
        RR = -Val(Ha(CurrentIndex).RadiusCurveType) * judg
        bHead = False
        bTail = False

        If StartCh >= astaa And StartCh <= pstaa Then
            dStart = StartCh
            Print #2, CX(xx, yy, astaa, alfaa1, RR, dStart, Offset)
            Print #2, CY(xx, yy, astaa, alfaa1, RR, dStart, Offset)
            ptCount = ptCount + 1
            bHead = True
        End If
        If astaa >= StartCh And astaa <= Endch Then
            dStart = astaa
            Print #2, CX(xx, yy, astaa, alfaa1, RR, dStart, Offset)
            Print #2, CY(xx, yy, astaa, alfaa1, RR, dStart, Offset)
            ptCount = ptCount + 1
            bHead = True
        End If
        If Endch >= astaa And Endch <= pstaa Then
            dEnd = Endch
            Print #2, CX(xx, yy, astaa, alfaa1, RR, Endch, Offset)
            Print #2, CY(xx, yy, astaa, alfaa1, RR, Endch, Offset)
            ptCount = ptCount + 1
            bTail = True
        End If
        If Endch = pstaa Then
            dEnd = pstaa
            Print #2, CX(xx, yy, astaa, alfaa1, RR, Endch, Offset)
            Print #2, CY(xx, yy, astaa, alfaa1, RR, Endch, Offset)
            ptCount = ptCount + 1
            bTail = True
        End If

        If bHead And bTail Then
            theda = (dEnd - dStart) / Abs(RR)
            RR = RR - Offset

                If (judg > 0) Then
                    clockwise = 1
                    RR = -RR
                Else
                    clockwise = -1
                End If

            lc = Abs(RR * theda)
            RR = Abs(RR)

            curveno = curveno + 1
            bulge(0, curveno) = ptCount - 2
'            bulge(1, curveno) = Abs((1 - Cos(lc / (2 * RR))) / Sin(lc / (2 * RR))) * clockwise
            bulge(1, curveno) = Abs(Tan(theda / 4)) * clockwise
        End If

'Case "CS"
'        LR = LeftRightByAzimuth(caldms(Ha(CurrentIndex + 1).Azimuth), caldms(Ha(CurrentIndex).Azimuth))
'        If Ha(CurrentIndex + 1).TSC = "SC" Then
'            lss = Val(Ha(CurrentIndex).length)
'            xx = Val(Ha(CurrentIndex).NE.Easting)
'            yy = Val(Ha(CurrentIndex).NE.Northing)
'            astaa = Val(Ha(CurrentIndex).Chainage)
'            pstaa = Val(Ha(CurrentIndex + 1).Chainage)
'                amzz = caldms(Ha(CurrentIndex).Azimuth)
'                RR1 = -Val(Ha(CurrentIndex - 1).RadiusCurveType) * LR
'                RR2 = -Val(Ha(CurrentIndex + 1).RadiusCurveType) * LR
'            If StartCh < astaa Then
'                dStart = astaa
'            End If
'            If StartCh >= astaa And StartCh <= pstaa Then
'                dStart = StartCh
'            End If
'            If Endch >= astaa And Endch <= pstaa Then
'                dEnd = Endch
'            End If
'            If Endch > pstaa Then
'                dEnd = pstaa
'            End If
'            ptno = Int(dEnd - dStart) + 1
'            Interval = (dEnd - dStart) / (ptno - 1)
'            If dEnd > dStart Then
'                For a = 0 To ptno - 1
'                        Print #2, EX(xx, yy, astaa, amzz, lss, RR1, RR2, astaa + a * Interval, Offset, "SPIRAL")
'                        Print #2, EY(xx, yy, astaa, amzz, lss, RR1, RR2, astaa + a * Interval, Offset, "SPIRAL")
'                        ptcount = ptcount + 1
'                Next
'            End If
'        Else
'            lss = Val(Ha(CurrentIndex).length)
'            xx = Val(Ha(CurrentIndex + 1).NE.Easting)
'            yy = Val(Ha(CurrentIndex + 1).NE.Northing)
'                    amzz = caldms(Ha(CurrentIndex + 1).Azimuth) + 180
'                    RR = Val(Ha(CurrentIndex - 1).RadiusCurveType) * LR
'                ptno = Int(dEnd - dStart) + 1
'                Interval = (dEnd - dStart) / (ptno - 1)
'            For a = ptno - 1 To 0 Step -1
'                    Print #2, sx(xx, yy, astaa, astaa + a * Interval, RR, lss, Offset, amzz, Ha(CurrentIndex).RadiusCurveType)
'                    Print #2, sy(xx, yy, astaa, astaa + a * Interval, RR, lss, Offset, amzz, Ha(CurrentIndex).RadiusCurveType)
'                    ptcount = ptcount + 1
'            Next
'        End If
    Case Else
    End Select
    Next
    Close #2
    ReDim pts(0 To ptCount * 3 - 1) As Double
    Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\pt.txt") For Input As #2
    For a = 1 To ptCount
        Line Input #2, textline
        pts(0 + 3 * (a - 1)) = Val(textline)
        Line Input #2, textline
        pts(1 + 3 * (a - 1)) = Val(textline)
        pts(2 + 3 * (a - 1)) = 0
    Next
    Close #2
    Set anObj = ThisDrawing.ModelSpace.AddPolyline(pts)
    For a = 1 To curveno
        anObj.SetBulge bulge(0, a), bulge(1, a)
    Next
    anObj.LinetypeGeneration = True

hOffsetCurve = anObj.Handle
End Function


Private Sub CommandButton3_Click()
    frmChainageMark.Hide
Again:
    On Error GoTo Finish
    p1 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.point"))
    
    If Err <> 0 Then
    frmChainageMark.show
    Else
repos:
    p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
    
    Call ChainageOffset(p1(0), p1(1), unch, unoffset1)
    Call ChainageOffset(p2(0), p2(1), dummy, unoffset)
'    Set anobj = ThisDrawing.ModelSpace.AddText(Format(unch, "0+000.000"), p1, 0.6)
restyle:
    If unch <> "OUT_OF_RANGE" Then
        TextHeight = TextBox7.Value
        
    Open AL_ANSIPath(mypath + "TrackName.ALD") For Random As #1 Len = Len(tn)
    Do
        Get #1, , tn
        If tn.index = UCase(Mid(ComboBox3.Text, 1, 4)) Then
        notext = "(" + Trim(tn.Name1) + ")"
        Exit Do
        End If
    Loop Until EOF(1)
    Close #1
    
    If notext = "(HSRM)" Then
    If unoffset1 > 0 Then
     notext = "(NB)"
    End If
    If unoffset1 < 0 Then
     notext = "(SB)"
    End If
    End If
        Call ChainageMark(TextBox6.Text, unch, notext, unoffset1, unoffset, stylec, styled, TextHeight)
    End If
    p2 = ThisDrawing.Utility.GetString(1, NL & Format(unch, "0,000.00") & "<Enter> to accept (U)ndo,(C)ancel,(S)tyle: ")
    Select Case (p2)
    Case "u", "U"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        anobj3.Erase
        GoTo repos
    Case "s", "S"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        anobj3.Erase
        frmChainageMark.show
        GoTo restyle
    Case "c", "C"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        anobj3.Erase
    Case Else
    End Select
        GoTo Again
    End If
Finish:
'Call UserForm_Terminate
Unload Me
End Sub

Private Sub CommandButton4_Click()
    frmChainageMark.Hide
    zcenter(2) = 0
    For a = 0 To HAQuantity - 1
    If Len(Trim(Ha(a).Chainage)) <> 0 Then
    TextHeight = TextBox7.Value
        
    Open AL_ANSIPath(mypath + "TrackName.ALD") For Random As #1 Len = Len(tn)
    Do
        Get #1, , tn
        If tn.index = UCase(Mid(ComboBox3.Text, 1, 4)) Then
        notext = "(" + Trim(tn.Name1) + ")"
        Exit Do
        End If
    Loop Until EOF(1)
    Close #1
    
    If notext = "(HSRM)" Then
     notext = ""
    End If
    
    
    zcenter(0) = Val(Ha(a).NE.Easting)
    zcenter(1) = Val(Ha(a).NE.Northing)
    AcadApplication.ZoomCenter zcenter, 28
Again:
    On Error Resume Next
    p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
restyle:
    If Err <> 0 Then
        GoTo Again
    Else
    
    Call ChainageOffset(p2(0), p2(1), dummy, unoffset)
        Select Case (Mid(ComboBox3.Text, 4, 1))
        Case "u", "U"
            notext = " UP"
        Case "d", "D"
            notext = " DN"
        Case "c", "C"
            notext = " RE"
        Case "p", "P"
            notext = " DE"
        Case Else
        End Select
        Select Case (Mid(ComboBox3.Text, 1, 3))
        Case "RX1", "RX3", "s06", "S06"
            notext = " UP-DN"
        Case "RX2", "RX4", "s10", "S10"
            notext = " DN-UP"
        Case "s14", "S14"
            notext = " DE-RE"
        Case "s16", "S16"
            notext = " RE-DE"
        Case "DWA"
            notext = " WASH"
        Case Else
        End Select
    
    Call ChainageMark(Ha(a).TSC + " ", Val(Ha(a).Chainage), notext, 0, unoffset, stylec, styled, TextHeight)
    End If
    p2 = ThisDrawing.Utility.GetString(1, NL & "<Enter> to accept (U)ndo,(C)ancel,(S)tyle: ")
    Select Case (p2)
    Case "u", "U"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        anobj3.Erase
        GoTo Again
    Case "s", "S"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        anobj3.Erase
        frmChainageMark.show
        GoTo restyle
    Case "c", "C"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        anobj3.Erase
    Case Else
    End Select
    End If
    Next
    Unload Me
End Sub

Private Sub CommandButton5_Click()
    CommandButton3.Enabled = True
    frmChainageMark.Hide
End Sub


Private Sub CommandButton6_Click()
    zcenter(2) = 0
    zcenter(0) = Val(Ha(ListBox1.ListIndex).NE.Easting)
    zcenter(1) = Val(Ha(ListBox1.ListIndex).NE.Northing)
    Set doc = ThisDrawing.Application.ActiveDocument
    AcadApplication.ZoomCenter zcenter, 28
End Sub

Private Sub CommandButton7_Click()
    frmChainageMark.Hide
    Set doc = ThisDrawing.Application.ActiveDocument
    zcenter(2) = 0
    If OptionButton2.Value Then
        If Ha(0).ContinuousChainage < Ha(1).ContinuousChainage Then
            TheChainage = Val(TextBox8.Value) + Val(Ha(0).Chainage) - Ha(0).ContinuousChainage 'Use continuous chainage
        Else
            TheChainage = Ha(0).ContinuousChainage - TextBox8.Value + Val(Ha(0).Chainage) 'Use continuous chainage
        End If
    Else
        TheChainage = TextBox8.Value
    End If
    
    
    Call CalXYA(TheChainage, TextBox9.Value, zcenter(0), zcenter(1), azi)
    AcadApplication.ZoomCenter zcenter, 28
Again:
repos:
    On Error Resume Next
    p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.textPosition"))
    If Err <> 0 Then
    frmChainageMark.show
    Else
    
    Call ChainageOffset(p2(0), p2(1), dummy, unoffset)
restyle:
    If unch <> "OUT_OF_RANGE" Then
        TextHeight = TextBox7.Value
        Open AL_ANSIPath(mypath + "TrackName.ALD") For Random As #1 Len = Len(tn)
        Do
            Get #1, , tn
            If tn.index = UCase(Mid(ComboBox3.Text, 1, 4)) Then
            notext = "(" + Trim(tn.Name1) + ")"
            Exit Do
            End If
        Loop Until EOF(1)
        Close #1
        
     
        Call ChainageMark(TextBox6.Text, TheChainage, notext, TextBox9.Value, unoffset, stylec, styled, TextHeight)
    End If
    p2 = ThisDrawing.Utility.GetString(1, NL & "<Enter> to accept (U)ndo,(C)ancel,(S)tyle: ")
    Select Case (p2)
    Case "u", "U"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        anobj3.Erase
        GoTo repos
    Case "s", "S"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        anobj3.Erase
       frmChainageMark.show
        GoTo restyle
    Case "c", "C"
        anObj.Erase
        anobj1.Erase
        anobj2.Erase
        anobj3.Erase
    Case Else
    End Select
    End If
    If Not continuemode Then
    Unload Me
    End If
End Sub

Private Sub CommandButton8_Click()
continuemode = True
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Output\macro.txt") For Input As #2
Do
    Line Input #2, temp
    If temp <> "" Then
        ComboBox3.Text = temp
    End If
    Line Input #2, temp
        TextBox8.Text = temp
    Line Input #2, temp
    If temp <> "" Then
        TextBox9.Text = temp
    End If
    Line Input #2, temp
    If temp <> "" Then
        TextBox6.Text = temp + " "
    End If
    Line Input #2, temp
    If temp <> "" Then
        ComboBox4.Text = temp
    End If
    Line Input #2, temp
    If temp <> "" Then
        TextBox5.Text = temp
    End If
    Line Input #2, temp
    If temp <> "" Then
        TextBox7.Text = temp
    End If
    Call CommandButton7_Click
Loop Until EOF(2)
Close #2
End Sub


Private Sub CommandButton9_Click()
Open AL_ANSIPath(ProgramPath + "\AlignmentTools\Outputspace.txt") For Append As #3
Dim TIES(0 To 1) As String
'TIES(0) =  ProgramPath+"\AlignmentTools\Program\Blocks\pctie.dwg"
'TIES(1) =  ProgramPath+"\AlignmentTools\Program\Blocks\woodtie.dwg"
TIES(0) = "Pctie"
TIES(1) = "Woodtie"
    OriginPoint(0) = 0
    OriginPoint(1) = 0
    OriginPoint(2) = 0
    frmChainageMark.Hide
Again:
    On Error Resume Next
    p1 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.startPosition"))
    p2 = ThisDrawing.Utility.GetPoint(, NL & AL_T("prm.endPosition"))
restyle:
    If Err <> 0 Then
        GoTo Again
    Else
    Call ChainageOffset(p1(0), p1(1), ch1, dummy)
    Call ChainageOffset(p2(0), p2(1), ch2, dummy)
    alltie = 0
    tieinc = 0
StartCh = ch1
    Endch = ch2
    If Endch < StartCh Then
        temp = Endch
        Endch = StartCh
        StartCh = temp
    End If
If TextBox10.Text <> "" Then
    If ch1 < ch2 Then
        temp = ch1
        ch1 = ch2
        ch2 = temp
    End If
    tieq = TextBox10.Value + 1
    rspacing = (ch1 - ch2) / tieq
            Call CalXYA(ch1, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowr", 1, 1, 1, insertionAng)
            Call CalXYA(ch2, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowf", 1, 1, 1, insertionAng)
            Call CalXYA((ch1 + ch2) / 2, 1.4, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 180)
            Set anObj = ThisDrawing.ModelSpace.AddText(Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieq, "0") + "@" + Format(rspacing * 1000, "000"), insertionPnt, 0.6)
            anObj.Rotate insertionPnt, insertionAng
            anObj.Layer = "0"
            anObj.VerticalAlignment = acVerticalAlignmentBottom
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, insertionPnt
       Print #3, ComboBox3.Text + Chr(9) + Format(ch1, "0+000.000") + Chr(9) + Format(ch2, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieq, "0") + "@" + Format(rspacing * 1000, "000")
    If CheckBox3.Value Then
        eno = tieq - 1
    Else
        eno = tieq
    End If
    For a = 1 To eno
        Call CalXYA(ch1 - rspacing * a, 0, insertionPnt(0), insertionPnt(1), Azimuth)
        insertionAng = WorksheetFunction.Radians(90 - Azimuth)
       Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, TIES(ComboBox8.ListIndex), 1, 1, 1, insertionAng)
              alltie = alltie + 1
    Next
       Print #3, ComboBox3.Text + Chr(9) + Format(StartCh, "0+000.000") + Chr(9) + Format(Endch, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(alltie, "0") + Chr(9) + "Quantity"
GoTo Finish
End If
If ch2 < ch1 Then
' Reverse-direction placement
    If Abs(ch2 - ch1) < 7.5 Then
    GoTo Average1
    End If
    If CheckBox4.Value Then
    GoTo Average1
    End If
    If CheckBox2.Value Then
        sno = 1
    Else
        sno = 0
    End If
       curloc = ch1
       tieinc = 0
        fch = ch1
    Do
        If TextBox11.Text <> "" Then
        curloc = curloc - TextBox11.Value
        curspac = TextBox11.Value
        Else
        curloc = curloc - 0.75
        curspac = spacing(curloc)
        If curspac = 0.6 Or curspac = 0.675 Then
           curloc = curloc + 0.75 - curspac
           reserved = 1
        End If
        End If
        
        If reserved = 1 And curspac = 0.75 Then
           curloc = curloc + 0.75 - spacetemp
           reserved = 0
           curspac = spacetemp
        End If
        
        Call CalXYA(curloc, 0, insertionPnt(0), insertionPnt(1), Azimuth)
        insertionAng = WorksheetFunction.Radians(90 - Azimuth)
       Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, TIES(ComboBox8.ListIndex), 1, 1, 1, insertionAng)
       tieinc = tieinc + 1
       alltie = alltie + 1
       If alltie = 1 Then
        spacetemp = curspac
       End If
        If spacetemp <> curspac Then
            Call CalXYA(fch, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowr", 1, 1, 1, insertionAng)
            rch = curloc + curspac
            Call CalXYA(rch, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowf", 1, 1, 1, insertionAng)
            
            Call CalXYA((rch + fch) / 2, 1.4, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 180)
            Set anObj = ThisDrawing.ModelSpace.AddText(Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieinc, "0") + "@" + Format(spacetemp * 1000, "000"), insertionPnt, 0.6)
            anObj.Rotate insertionPnt, insertionAng
            anObj.Layer = "0"
            anObj.VerticalAlignment = acVerticalAlignmentBottom
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, insertionPnt
       Print #3, ComboBox3.Text + Chr(9) + Format(fch, "0+000.000") + Chr(9) + Format(rch, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieinc - 1, "0") + "@" + Format(spacetemp * 1000, "000")

            fch = rch
            tieinc = 1
            spacetemp = curspac
        End If
    Loop Until curloc < ch2 + 4.5
    ch1 = curloc
            Call CalXYA(fch, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowr", 1, 1, 1, insertionAng)
            Call CalXYA(ch1, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowf", 1, 1, 1, insertionAng)
            Call CalXYA((ch1 + fch) / 2, 1.4, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 180)
            Set anObj = ThisDrawing.ModelSpace.AddText(Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieinc, "0") + "@" + Format(spacetemp * 1000, "000"), insertionPnt, 0.6)
            anObj.Rotate insertionPnt, insertionAng
            anObj.Layer = "0"
            anObj.VerticalAlignment = acVerticalAlignmentBottom
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, insertionPnt
       Print #3, ComboBox3.Text + Chr(9) + Format(fch, "0+000.000") + Chr(9) + Format(ch1, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieinc, "0") + "@" + Format(spacetemp * 1000, "000")
Average1:
    curspac = WorksheetFunction.Min(spacing(ch1), spacing(ch2))
    tieq = WorksheetFunction.RoundUp((ch1 - ch2) / curspac, 0)
    rspacing = (ch1 - ch2) / tieq
            Call CalXYA(ch1, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowr", 1, 1, 1, insertionAng)
            Call CalXYA(ch2, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowf", 1, 1, 1, insertionAng)
            Call CalXYA((ch1 + ch2) / 2, 1.4, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 180)
            Set anObj = ThisDrawing.ModelSpace.AddText(Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieq, "0") + "@" + Format(rspacing * 1000, "000"), insertionPnt, 0.6)
            anObj.Rotate insertionPnt, insertionAng
            anObj.Layer = "0"
            anObj.VerticalAlignment = acVerticalAlignmentBottom
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, insertionPnt
       Print #3, ComboBox3.Text + Chr(9) + Format(ch1, "0+000.000") + Chr(9) + Format(ch2, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieq, "0") + "@" + Format(rspacing * 1000, "000")
    If CheckBox3.Value Then
        eno = tieq - 1
    Else
        eno = tieq
    End If
    For a = 1 To eno
        Call CalXYA(ch1 - rspacing * a, 0, insertionPnt(0), insertionPnt(1), Azimuth)
        insertionAng = WorksheetFunction.Radians(90 - Azimuth)
       Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, TIES(ComboBox8.ListIndex), 1, 1, 1, insertionAng)
              alltie = alltie + 1
    Next
       Print #3, ComboBox3.Text + Chr(9) + Format(StartCh, "0+000.000") + Chr(9) + Format(Endch, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(alltie, "0") + Chr(9) + "Quantity"
Else
'Forward-direction placement
    If Abs(ch2 - ch1) < 7.5 Then
    GoTo Average2
    End If
    If CheckBox4.Value Then
    GoTo Average2
    End If
    If CheckBox2.Value Then
        sno = 1
    Else
        sno = 0
    End If
       curloc = ch1
       tieinc = 0
        fch = ch1
    Do
        If TextBox11.Text <> "" Then
        curloc = curloc + TextBox11.Value
        curspac = TextBox11.Value
        Else
        curloc = curloc + 0.75
        curspac = spacing(curloc)
        If curspac = 0.6 Or curspac = 0.675 Then
           curloc = curloc - 0.75 + curspac
           reserved = 1
        End If
        End If
        
        If reserved = 1 And curspac = 0.75 Then
           curloc = curloc - 0.75 + spacetemp
           reserved = 0
           curspac = spacetemp
        End If
        
        Call CalXYA(curloc, 0, insertionPnt(0), insertionPnt(1), Azimuth)
        insertionAng = WorksheetFunction.Radians(90 - Azimuth)
       Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, TIES(ComboBox8.ListIndex), 1, 1, 1, insertionAng)
       tieinc = tieinc + 1
       alltie = alltie + 1
       If alltie = 1 Then
        spacetemp = curspac
       End If
        If spacetemp <> curspac Then
            Call CalXYA(fch, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowf", 1, 1, 1, insertionAng)
            rch = curloc - curspac
            Call CalXYA(rch, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowr", 1, 1, 1, insertionAng)
            
            Call CalXYA((rch + fch) / 2, 1.4, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 180)
            Set anObj = ThisDrawing.ModelSpace.AddText(Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieinc, "0") + "@" + Format(spacetemp * 1000, "000"), insertionPnt, 0.6)
            anObj.Rotate insertionPnt, insertionAng
            anObj.Layer = "0"
            anObj.VerticalAlignment = acVerticalAlignmentBottom
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, insertionPnt
       Print #3, ComboBox3.Text + Chr(9) + Format(fch, "0+000.000") + Chr(9) + Format(rch, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieinc - 1, "0") + "@" + Format(spacetemp * 1000, "000")

            fch = rch
            tieinc = 1
            spacetemp = curspac
        End If
    Loop Until curloc > ch2 - 4.5
    ch1 = curloc
            Call CalXYA(fch, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowf", 1, 1, 1, insertionAng)
            Call CalXYA(ch1, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowr", 1, 1, 1, insertionAng)
            Call CalXYA((ch1 + fch) / 2, 1.4, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 180)
            Set anObj = ThisDrawing.ModelSpace.AddText(Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieinc, "0") + "@" + Format(spacetemp * 1000, "000"), insertionPnt, 0.6)
            anObj.Rotate insertionPnt, insertionAng
            anObj.Layer = "0"
            anObj.VerticalAlignment = acVerticalAlignmentBottom
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, insertionPnt
       Print #3, ComboBox3.Text + Chr(9) + Format(fch, "0+000.000") + Chr(9) + Format(ch1, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieinc - 1, "0") + "@" + Format(spacetemp * 1000, "000")
Average2:
    curspac = WorksheetFunction.Min(spacing(ch1), spacing(ch2))
    tieq = WorksheetFunction.RoundUp((ch2 - ch1) / curspac, 0)
    rspacing = (ch2 - ch1) / tieq
            Call CalXYA(ch1, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowf", 1, 1, 1, insertionAng)
            Call CalXYA(ch2, 0, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth)
            Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, "darrowr", 1, 1, 1, insertionAng)
            Call CalXYA((ch1 + ch2) / 2, 1.4, insertionPnt(0), insertionPnt(1), Azimuth)
            insertionAng = WorksheetFunction.Radians(90 - Azimuth + 180)
            Set anObj = ThisDrawing.ModelSpace.AddText(Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieq, "0") + "@" + Format(rspacing * 1000, "000"), insertionPnt, 0.6)
            anObj.Rotate insertionPnt, insertionAng
            anObj.Layer = "0"
            anObj.VerticalAlignment = acVerticalAlignmentBottom
            anObj.HorizontalAlignment = acHorizontalAlignmentCenter
            anObj.Move OriginPoint, insertionPnt
       Print #3, ComboBox3.Text + Chr(9) + Format(ch1, "0+000.000") + Chr(9) + Format(ch2, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(tieq, "0") + "@" + Format(rspacing * 1000, "000")
    If CheckBox3.Value Then
        eno = tieq - 1
    Else
        eno = tieq
    End If
    For a = 1 To eno
        Call CalXYA(ch2 - rspacing * a, 0, insertionPnt(0), insertionPnt(1), Azimuth)
        insertionAng = WorksheetFunction.Radians(90 - Azimuth)
       Set anObj = ThisDrawing.ModelSpace.InsertBlock(insertionPnt, TIES(ComboBox8.ListIndex), 1, 1, 1, insertionAng)
              alltie = alltie + 1
    Next
       Print #3, ComboBox3.Text + Chr(9) + Format(StartCh, "0+000.000") + Chr(9) + Format(Endch, "0+000.000") + Chr(9) + Mid(TIES(ComboBox8.ListIndex), 1, 1) + "-" + Format(alltie, "0") + Chr(9) + "Quantity"
End If
'    frmChainageMark.Show
Finish:
Close #3
End If
End Sub

Private Sub Frame1_Click()

End Sub

Private Sub SpinButton3_SpinDown()
If ComboBox4.ListIndex = 11 Then
    ComboBox4.ListIndex = 0
Else
    ComboBox4.ListIndex = ComboBox4.ListIndex + 1
End If
End Sub

Private Sub SpinButton3_SpinUp()
If ComboBox4.ListIndex = 0 Then
    ComboBox4.ListIndex = 11
Else
    ComboBox4.ListIndex = ComboBox4.ListIndex - 1
End If
End Sub




Private Sub UserForm_Initialize()
    AL_ApplyForm Me   ' i18n: apply captions of the current language
' Initial value section
   Dim fso
   Set fso = CreateObject("Scripting.FileSystemObject")
ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
If ProgramPath = "123" Then
    If (fso.FileExists(AL_Root() & "\ini\chmark.ini")) Then
        SaveSetting "AlignmentTools", "AppData", "Path", "D:"
    Else
        MsgBox AL_T("msg.reinstallingTheAlignmentToolsWith")
    End If
End If

    Image1.AutoSize = True
ComboBox4.AddItem AL_T("lst.style1")
ComboBox4.AddItem AL_T("lst.style2")
ComboBox4.AddItem AL_T("lst.style3")
ComboBox4.AddItem AL_T("lst.style4")
ComboBox4.AddItem AL_T("lst.style5")
ComboBox4.AddItem AL_T("lst.style6")
ComboBox4.AddItem AL_T("lst.depot1")
ComboBox4.AddItem AL_T("lst.depot2")
ComboBox4.AddItem AL_T("lst.depot3")
ComboBox4.AddItem AL_T("lst.depot4")
ComboBox4.AddItem AL_T("lst.depot5")
ComboBox4.AddItem AL_T("lst.depot6")
    ComboBox4.ListIndex = 0

ComboBox8.AddItem AL_T("lst.sleeperPC")
ComboBox8.AddItem AL_T("lst.sleeperWood")
    ComboBox8.ListIndex = 0

' ComboBox5
    mypath = ProgramPath + "\AlignmentTools\DataTable\"  ' Specify the path.
    Myname = DirFirst(mypath, vbDirectory) ' Find the first subdirectory.
    Do While Myname <> ""   ' Run the loop.
        ' Skip the current and parent directories.
        If Myname <> "." And Myname <> ".." Then
            ' Use a bit comparison to make sure MyName is a directory.
            If AL_IsDir(mypath & Myname) Then
                ComboBox5.AddItem Myname  ' Display the directory name.
                Debug.Print Myname    ' Display entry only if it
            End If    ' it represents a directory.
    '            ActiveCell.Value = myname
    '            ActiveCell.offset(1, 0).Activate
        End If
        Myname = DirNext()    ' Find the next directory.
    Loop
        PrjName = GetSetting(appName:="AlignmentTools", Section:="PrjName", _
                           key:="PrjName", Default:="123")
        If PrjName = "123" Or PrjName = "" Then
            ComboBox5.ListIndex = 0
        Else
            ComboBox5.Value = PrjName
        End If
    
    
' ComboBox3
    mypath = ProgramPath + "\AlignmentTools\DataTable\" + ComboBox5.Text + "\" ' Specify the path.
    Myname = DirFirst(mypath + "*.ald") ' Find the first subdirectory.
    Do While Myname <> ""   ' Run the loop.
        ' Skip the current and parent directories.
        If Myname <> "." And Myname <> ".." Then
            ' Use a bit comparison to make sure MyName is a directory.
    
            If Mid(Myname, 5, 1) = "H" Or Mid(Myname, 5, 1) = "h" Then
                ComboBox3.AddItem Myname  ' Display the directory name.
            End If
        End If
        Myname = DirNext()    ' Find the next directory.
    Loop
    AldName = GetSetting(appName:="AlignmentTools", Section:="PrjALD", _
                           key:=ComboBox5.Text, Default:="123")
    If AldName = "123" Then
        ComboBox3.ListIndex = 0
    Else
        ComboBox3.Value = AldName
    End If
'ComboBox6
    Myname = DirFirst(mypath + "*.ald") ' Find the first subdirectory.
    Do While Myname <> ""   ' Run the loop.
        ' Skip the current and parent directories.
        If Myname <> "." And Myname <> ".." Then
            ' Use a bit comparison to make sure MyName is a directory.
    
            If Mid(Myname, 5, 1) = "V" Or Mid(Myname, 5, 1) = "v" Then
                ComboBox6.AddItem Myname  ' Display the directory name.
            End If
        End If
        Myname = DirNext()    ' Find the next directory.
    Loop
    AldName = GetSetting(appName:="AlignmentTools", Section:="PrjVALD", _
                       key:=ComboBox5.Text, Default:="123")
    If AldName = "123" Then
        ComboBox6.ListIndex = 0
    Else
        ComboBox6.Value = AldName
    End If
    
'Blocks in the drawing
For Each blk In ThisDrawing.Blocks
    If Mid(blk.name, 1, 1) <> "*" Then
        ComboBox7.AddItem blk.name
    End If
Next
If ComboBox7.ListCount > 0 Then
    ComboBox7.ListIndex = 0
End If

    Dim XDoc As DOMDocument, root As Object, elem As Object
    Set XDoc = CreateObject("MSXML2.DOMDocument")
    XDoc.Load mypath + "RFSpacingRule.xml"
    
    Set Routes = XDoc.SelectNodes("./RFSpacing/route")
    Dim Line As IXMLDOMElement
    
    For Each Line In Routes
        ComboRoute.AddItem Line.getAttribute("name")
    Next
    
'If (fso.FileExists(ProgramPath + "\ini\chmark.ini")) Then
'    Open ProgramPath + "\ini\chmark.ini" For Input As #2
'        Line Input #2, aldfile1
'        ComboBox3.Text = aldfile1
'        Line Input #2, aldfile1
'        ComboBox4.Text = aldfile1
'        Line Input #2, aldfile1
'        ComboBox8.Text = aldfile1
'        Line Input #2, aldfile1
'        ComboBox6.Text = aldfile1
'
'        Line Input #2, aldfile1
'        TextBox5.Text = aldfile1
'        Line Input #2, aldfile1
'        TextBox6.Text = aldfile1
'        Line Input #2, aldfile1
'        TextBox7.Text = aldfile1
'        Line Input #2, aldfile1
'        TextBox8.Text = aldfile1
'        Line Input #2, aldfile1
'        TextBox9.Text = aldfile1
'        Line Input #2, aldfile1
'        TextBox10.Text = aldfile1
'        Line Input #2, aldfile1
'        TextBox11.Text = aldfile1
'
'        Line Input #2, aldfile1
'        CheckBox1.Value = aldfile1
'        Line Input #2, aldfile1
'        CheckBox2.Value = aldfile1
'        Line Input #2, aldfile1
'        CheckBox3.Value = aldfile1
'        Line Input #2, aldfile1
'        CheckBox4.Value = aldfile1
'    Close #2
'End If

    CBText4 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="CBText4", Default:=AL_T("lst.style1"))
    CBText5 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="CBText5", Default:=AL_T("lst.sleeperPC"))
    CBText7 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="CBText7", Default:=AL_Name("route.default"))
    ComboBox4.Text = AL_Localize(CBText4)
    ComboBox8.Text = AL_Localize(CBText5)
    ComboRoute.Text = CBText7

    TBText5 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="TBText5", Default:="200")
    TBText6 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="TBText6", Default:="")
    TBText7 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="TBText7", Default:="3")
    TBText8 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="TBText8", Default:="250")
    TBText9 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="TBText9", Default:="0")
    TBText10 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="TBText10", Default:="")
    TBText11 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="TBText11", Default:="")
    TextBox5.Text = TBText5
    TextBox6.Text = TBText6
    TextBox7.Text = TBText7
    TextBox8.Text = TBText8
    TextBox9.Text = TBText9
    TextBox10.Text = TBText10
    TextBox11.Text = TBText11
    
    CBValue1 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="CBValue1", Default:="False")
    CBValue2 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="CBValue2", Default:="True")
    CBValue3 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="CBValue3", Default:="True")
    CBValue4 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="CBValue4", Default:="False")
    CheckBox1.Value = CBValue1
    CheckBox2.Value = CBValue2
    CheckBox3.Value = CBValue3
    CheckBox4.Value = CBValue4
    
    OBValue1 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="OBValue1", Default:="True")
    OBValue2 = GetSetting(appName:="AlignmentTools", Section:="ChainageMarkForm", _
                       key:="OBValue2", Default:="False")
    OptionButton1.Value = OBValue1
    OptionButton2.Value = OBValue2
    
End Sub

'loadAD
Sub loadAD()
    ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    mypath = ProgramPath + "\AlignmentTools\DataTable\" + ComboBox5.Text + "\" ' Specify the path.
    Dim fso
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not (fso.FileExists(mypath + ComboBox3.Value)) Then
        ComboBox3.ListIndex = 0
        Exit Sub
    End If
    index = 0
    ArcIndex = 0
    ListBox1.Clear
    Open AL_ANSIPath(mypath + ComboBox3.Value) For Random As #1 Len = Len(Ha(1))
    Do
        Get #1, , Ha(index)
        ListBox1.AddItem Ha(index).TSC + " " _
            + Format(Ha(index).Chainage, "0000.00000") + " " _
            + Format(Ha(index).length, "0000.00000") + " " _
            + Format(Ha(index).RadiusCurveType, "     0000.000") + " " _
            + Ha(index).CircularCurveNo
        
        If (Mid(Ha(index).TSC, 2, 1) = "C") Then
            If (Val(Ha(index).length) / Val(Ha(index).RadiusCurveType)) >= 4 * Atn(1) Then '4*atn(1)=PI
                ArcIndex = ArcIndex + 1
            End If
        End If
        index = index + 1
            
    Loop Until EOF(1)
    Close #1
    HAQuantity = index - 1
    HBQuantity = HAQuantity + ArcIndex * 2 'Testing shows 3 segments are needed, each curve's central angle no more than 120 degrees.
    ListBox1.ListIndex = 0
    index = 0
    For a = 0 To HAQuantity
        HB(index) = Ha(a)
        index = index + 1
        If (Mid(Ha(a).TSC, 2, 1) = "C") Then
            If (Val(Ha(a).length) / Val(Ha(a).RadiusCurveType)) >= 4 * Atn(1) Then
            For b = 1 To 2
                HB(index) = Ha(a)
                HB(index).TSC = "CC"
                Call CalXYA(Val(Ha(a).length) * b / 3 + Val(Ha(a).Chainage), 0, East, North, Azimuth)
                HB(index).NE.Easting = Format(East, "0.00000")
                HB(index).NE.Northing = Format(North, "0.00000")
                HB(index).Chainage = Format(Val(Ha(a).length) * b / 3 + Val(Ha(a).Chainage), "0.00000")
                HB(index).ContinuousChainage = Format(Val(Ha(a).length) / 2 + Val(Ha(a).ContinuousChainage), "0.00000")
                HB(index).Azimuth = dms(Azimuth)
                HB(index).length = Format(Val(Ha(a).length) / 2, "0.00000")
                HB(a).length = HB(index).length
                index = index + 1
            Next
            End If
        End If
    Next
End Sub

'loadVAD
Sub loadVAD()
    ProgramPath = GetSetting(appName:="AlignmentTools", Section:="AppData", _
                       key:="Path", Default:="D:")
    mypath = ProgramPath + "\AlignmentTools\DataTable\" + ComboBox5.Text + "\" ' Specify the path.
    Dim fso
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not (fso.FileExists(mypath + ComboBox6.Value)) Then
        ComboBox6.ListIndex = 0
        Exit Sub
    End If
    index = 0
    Open AL_ANSIPath(mypath + ComboBox6.Value) For Random As #1 Len = Len(VA(1))
    Do
        Get #1, , VA(index)
        index = index + 1
    Loop Until EOF(1)
    Close #1
    VAQuantity = index - 1
End Sub


Private Sub ChainageMark(Mark1, Chainage, Mark2, la, lb, lc, ld, THeight)
    Dim DwgScale As Double
    Dim minExt As Variant
    Dim maxExt As Variant
    Dim ac(0 To 2) As Double
    Dim bc(0 To 2) As Double
    Dim cc(0 To 2) As Double
    Dim dc(0 To 2) As Double
    OriginPoint(0) = 0
    OriginPoint(1) = 0
    OriginPoint(2) = 0
    insertionPnt(0) = 0
    insertionPnt(1) = 0
    insertionPnt(2) = 0
    ac(2) = 0
    bc(2) = 0
    cc(2) = 0
    dc(2) = 0
    DwgScale = TextBox5.Value 'Plot scale
    Call CalXYA(Chainage, la, ac(0), ac(1), Azimuth)
    Call CalXYA(Chainage, la + lb, bc(0), bc(1), Azimuth)
    'Text position
    Call CalXYA(Chainage + lb * DwgScale / 10 / 1000, Val(Mark2), dc(0), dc(1), Azimuth)
   If Abs(lc) = 1 Then
    insertionAng = WorksheetFunction.Radians(90 - Azimuth)
    Else
    insertionAng = WorksheetFunction.Radians(-Azimuth)
    End If
    If OptionButton2.Value Then
        If Ha(0).ContinuousChainage < Ha(1).ContinuousChainage Then
            TheChainage = Chainage - Ha(0).Chainage + Ha(0).ContinuousChainage 'Use continuous chainage
        Else
            TheChainage = Ha(0).ContinuousChainage - (Chainage - Ha(0).Chainage) 'Use continuous chainage
        End If
    Else
        TheChainage = Chainage
    End If
    marktext = Mark1 + Format(TheChainage, "0+000.000") + Mark2
        Set anObj = ThisDrawing.ModelSpace.AddText(marktext, insertionPnt, THeight * DwgScale / 1000)
    ' Follwing code returns minimum and maximum extents of an object. Note that minimum
    ' and maximum extents are returned as Variant
    anObj.ScaleFactor = 0.75
    anObj.GetBoundingBox minExt, maxExt

    With anObj
        .color = acGreen
        Select Case (lb)
        Case Is > 0
            Select Case (lc)
            Case 1
                Select Case (ld)
                Case 1
                    Call CalXYA(Chainage + THeight * DwgScale / 1000, _
                        la + lb - _
                        THeight * DwgScale / 1000 / 5, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case -1
                    Call CalXYA(Chainage + THeight * DwgScale / 1000, _
                        la + lb + _
                        THeight * DwgScale / 1000 / 10 * 2, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case 2
                    Call CalXYA(Chainage + THeight * DwgScale / 1000, _
                        la + lb - _
                        THeight * DwgScale / 1000 / 5, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case -2
                    Call CalXYA(Chainage + THeight * DwgScale / 1000, _
                        la + lb + _
                        THeight * DwgScale / 1000 / 10 * 2, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case Else
                End Select
            Case 0
                Select Case (ld)
                Case 1
                    Call CalXYA(Chainage + THeight * DwgScale / 1000 / 5, _
                        la + lb + _
                        THeight * DwgScale / 1000, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case -1
                    Call CalXYA(Chainage - THeight * DwgScale / 1000 / 10 * 2, _
                        la + lb + _
                        THeight * DwgScale / 1000, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case 2
                    Call CalXYA(Chainage + THeight * DwgScale / 1000 / 5, _
                        la + lb + _
                        THeight * DwgScale / 1000, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case -2
                    Call CalXYA(Chainage - THeight * DwgScale / 1000 / 10 * 2, _
                        la + lb + _
                        THeight * DwgScale / 1000, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case Else
                End Select
            Case -1
                Select Case (ld)
                Case 1
                    Call CalXYA(Chainage - THeight * DwgScale / 1000, _
                        la + lb - _
                        THeight * DwgScale / 1000 / 5, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case -1
                    Call CalXYA(Chainage - THeight * DwgScale / 1000, _
                        la + lb + _
                        THeight * DwgScale / 1000 / 10 * 2, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case 2
                    Call CalXYA(Chainage - THeight * DwgScale / 1000, _
                        la + lb - _
                        THeight * DwgScale / 1000 / 5, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case -2
                    Call CalXYA(Chainage - THeight * DwgScale / 1000, _
                        la + lb + _
                        THeight * DwgScale / 1000 / 10 * 2, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case Else
                End Select
            Case Else
            End Select
        Case Is < 0
            Select Case (lc)
            Case 1
                Select Case (ld)
                Case 1
                    Call CalXYA(Chainage + THeight * DwgScale / 1000, _
                        la + lb - _
                        THeight * DwgScale / 1000 / 5, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case -1
                    Call CalXYA(Chainage + THeight * DwgScale / 1000, _
                        la + lb + _
                        THeight * DwgScale / 1000 / 10 * 2, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case 2
                    Call CalXYA(Chainage + THeight * DwgScale / 1000, _
                        la + lb - _
                        THeight * DwgScale / 1000 / 5, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case -2
                    Call CalXYA(Chainage + THeight * DwgScale / 1000, _
                        la + lb + _
                        THeight * DwgScale / 1000 / 10 * 2, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case Else
                End Select
            Case 0
                Select Case (ld)
                Case 1
                    Call CalXYA(Chainage + THeight * DwgScale / 1000 / 5, _
                        la + lb - _
                        THeight * DwgScale / 1000, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case -1
                    Call CalXYA(Chainage - THeight * DwgScale / 1000 / 10 * 2, _
                        la + lb - _
                        THeight * DwgScale / 1000, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case 2
                    Call CalXYA(Chainage + THeight * DwgScale / 1000 / 5, _
                        la + lb - _
                        THeight * DwgScale / 1000, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case -2
                    Call CalXYA(Chainage - THeight * DwgScale / 1000 / 10 * 2, _
                        la + lb - _
                        THeight * DwgScale / 1000, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case Else
                End Select
            Case -1
                Select Case (ld)
                Case 1
                    Call CalXYA(Chainage - THeight * DwgScale / 1000, _
                        la + lb - _
                        THeight * DwgScale / 1000 / 5, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case -1
                    Call CalXYA(Chainage - THeight * DwgScale / 1000, _
                        la + lb + _
                        THeight * DwgScale / 1000 / 10 * 2, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentRight
                    .Move OriginPoint, dc
                Case 2
                    Call CalXYA(Chainage - THeight * DwgScale / 1000, _
                        la + lb - _
                        THeight * DwgScale / 1000 / 5, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentTop
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case -2
                    Call CalXYA(Chainage - THeight * DwgScale / 1000, _
                        la + lb + _
                        THeight * DwgScale / 1000 / 10 * 2, dc(0), dc(1), Azimuth)
                    .Rotate insertionPnt, insertionAng + WorksheetFunction.Radians(180)
                    .VerticalAlignment = acVerticalAlignmentBottom
                    .HorizontalAlignment = acHorizontalAlignmentLeft
                    .Move OriginPoint, dc
                Case Else
                End Select
            Case Else
            End Select
        Case Else
        End Select
    End With
    
        If lc = 0 Then
            Call CalXYA(Chainage, la + lb + _
            (maxExt(0) - minExt(0)) * Abs(lb) / lb _
            + THeight * DwgScale / 1000 * Abs(lb) / lb _
            , cc(0), cc(1), Azimuth)
        Else
            Call CalXYA(Chainage + lc * (maxExt(0) - minExt(0) + _
            THeight * DwgScale / 1000), la + lb, cc(0), cc(1), Azimuth)
        End If
        If CheckBox1.Value = 0 Then
        Set anobj1 = ThisDrawing.ModelSpace.AddLine(ac, bc)
        Set anobj2 = ThisDrawing.ModelSpace.AddLine(bc, cc)
        Set anobj3 = ThisDrawing.ModelSpace.AddCircle(ac, 0.25)
        anobj1.color = acGreen
        anobj2.color = acGreen
        anobj3.color = acGreen
End If
End Sub
Function spacing(ch)
            For a = 1 To HAQuantity - 1
                If Val(Ha(a).Chainage) > Val(ch) Then
                    CurrentIndex = a - 1
                    Exit For
                Else
                    If Val(Ha(a).Chainage) = Val(ch) Then
                    CurrentIndex = a
                    End If
                End If
            Next
    CurveRadius = 1000
    Select Case (Mid(Ha(CurrentIndex).TSC, 1, 2))
    Case "TC"
        CurveRadius = Val(Ha(CurrentIndex).RadiusCurveType)
        Select Case (CurveRadius)
        Case Is > 800
            spacing = 0.75
        Case 450.00001 To 800
            spacing = 0.675
        Case Is <= 450
            spacing = 0.6
        Case Else
        End Select
    Case "CT", "TT"
        If ch - Val(Ha(CurrentIndex).Chainage) < 15 Then
         CurveRadius = Val(Ha(CurrentIndex - 1).RadiusCurveType)
        End If
        If Val(Ha(CurrentIndex + 1).Chainage) - ch < 15 Then
         CurveRadius = Val(Ha(CurrentIndex + 1).RadiusCurveType)
        End If
        If CurveRadius = 0 Then
            CurveRadius = 1000
        End If
        Select Case (CurveRadius)
        Case Is > 800
            spacing = 0.75
        Case 450.00001 To 800
            spacing = 0.675
        Case Is <= 450
            spacing = 0.6
        Case Else
        End Select
    Case Else
    End Select
End Function

Sub CalXYA(ch, woffset, East, North, Azimuth)
            For a = 1 To HAQuantity - 1
                If Val(Ha(a).Chainage) > Val(ch) Then
                    CurrentIndex = a - 1
                    Exit For
                Else
                    If Val(Ha(a).Chainage) = Val(ch) Then
                    CurrentIndex = a
                    End If
                End If
            Next
'    MsgBox HA(CurrentIndex).CircularCurveNo
    Select Case Ha(CurrentIndex).TSC
    Case "TT", "CT", "ST"
        astaa = Val(Ha(CurrentIndex).Chainage)
        pstaa = ch
        xx = Val(Ha(CurrentIndex).NE.Easting)
        yy = Val(Ha(CurrentIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            WW = woffset
        If pstaa = astaa Then
        If WW = 0 Then
            East = xx
            North = yy
            Azimuth = amzz
        Else
            East = tx(xx, yy, amzz + 90, 0, WW, 0)
            North = ty(xx, yy, amzz + 90, 0, WW, 0)
            Azimuth = amzz
        End If
        Else
            East = _
                tx(xx, yy, amzz, astaa, pstaa, WW)
            North = _
                ty(xx, yy, amzz, astaa, pstaa, WW)
            Azimuth = amzz
        End If
    Case "TS", "SS"
        astaa = Val(Ha(CurrentIndex).Chainage)
        pstaa = ch
        xx = Val(Ha(CurrentIndex).NE.Easting)
        yy = Val(Ha(CurrentIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            WW = woffset
        If pstaa = astaa Then
        If WW = 0 Then
            East = xx
            North = yy
            Azimuth = amzz
        Else
            East = tx(xx, yy, amzz + 90, 0, WW, 0)
            North = ty(xx, yy, amzz + 90, 0, WW, 0)
            Azimuth = amzz
        End If
        Else
            RR = -Val(Ha(CurrentIndex + 1).RadiusCurveType) _
                    * LeftRightByAzimuth(Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2) / 60 + _
                    Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6) / 3600, (Mid(Ha(CurrentIndex).Azimuth, 1, 3) / 1 + Mid(Ha(CurrentIndex).Azimuth, 5, 2) / 60 _
                    + Mid(Ha(CurrentIndex).Azimuth, 8, 6) / 3600))
            lss = Val(Ha(CurrentIndex).length)
            East = _
                sx(xx, yy, astaa, pstaa, RR, lss, WW, amzz, Ha(CurrentIndex).RadiusCurveType)
            North = _
                sy(xx, yy, astaa, pstaa, RR, lss, WW, amzz, Ha(CurrentIndex).RadiusCurveType)
            Azimuth = sa(astaa, pstaa, RR, lss, amzz, Ha(CurrentIndex).RadiusCurveType)
        End If
    Case "SC", "CC", "TC"
        astaa = Val(Ha(CurrentIndex).Chainage)
        pstaa = ch
        xx = Val(Ha(CurrentIndex).NE.Easting)
        yy = Val(Ha(CurrentIndex).NE.Northing)
            DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
            MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
            ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
            amzz = cdms(DD, MM, ss)
            WW = woffset
        If pstaa = astaa Then
        If WW = 0 Then
            East = xx
            North = yy
            Azimuth = amzz
        Else
            East = tx(xx, yy, amzz + 90, 0, WW, 0)
            North = ty(xx, yy, amzz + 90, 0, WW, 0)
            Azimuth = amzz
        End If
        Else
        RR = Val(Ha(CurrentIndex).RadiusCurveType)
        judg = Sgn(tw(xx, yy, _
        caldms(Ha(CurrentIndex).Azimuth), 0, Val(Ha(CurrentIndex + 1).NE.Easting), Val(Ha(CurrentIndex + 1).NE.Northing)))
            If (judg < 0) Then
                RR = -RR
            End If
            East = _
                CX(xx, yy, astaa, amzz, RR, pstaa, WW)
            North = _
                CY(xx, yy, astaa, amzz, RR, pstaa, WW)
            Azimuth = CA(xx, yy, astaa, amzz, RR, pstaa, WW)
        End If
    Case "CS"
        LR = LeftRightByAzimuth(caldms(Ha(CurrentIndex).Azimuth), caldms(Ha(CurrentIndex + 1).Azimuth))
        If Ha(CurrentIndex + 1).TSC = "SC" Then
            astaa = Val(Ha(CurrentIndex).Chainage)
            pstaa = ch
            xx = Val(Ha(CurrentIndex).NE.Easting)
            yy = Val(Ha(CurrentIndex).NE.Northing)
                DD = Val(Mid(Ha(CurrentIndex).Azimuth, 1, 3))
                MM = Val(Mid(Ha(CurrentIndex).Azimuth, 5, 2))
                ss = Val(Mid(Ha(CurrentIndex).Azimuth, 8, 6))
                alfaa1 = cdms(DD, MM, ss)
                WW = woffset
            If pstaa = astaa Then
        If WW = 0 Then
            East = xx
            North = yy
            Azimuth = amzz - 180
        Else
            East = tx(xx, yy, alfaa1 + 90, 0, WW, 0)
            North = ty(xx, yy, alfaa1 + 90, 0, WW, 0)
            Azimuth = amzz - 180
        End If
            Else
                RR1 = Val(Ha(CurrentIndex - 1).RadiusCurveType) * LR
                RR2 = Val(Ha(CurrentIndex + 1).RadiusCurveType) * LR
                lee = Val(Ha(CurrentIndex).length)
                East = _
                    EX(xx, yy, astaa, alfaa1, lee, RR1, RR2, pstaa, WW, Trim(Ha(CurrentIndex).RadiusCurveType))
                North = _
                    EY(xx, yy, astaa, alfaa1, lee, RR1, RR2, pstaa, WW, Trim(Ha(CurrentIndex).RadiusCurveType))
                Azimuth = Ea(astaa, alfaa1, lee, RR1, RR2, pstaa, Trim(Ha(CurrentIndex).RadiusCurveType))
            End If
        Else
            astaa = 0
            pstaa = Val(Ha(CurrentIndex + 1).Chainage) - ch
            xx = Val(Ha(CurrentIndex + 1).NE.Easting)
            yy = Val(Ha(CurrentIndex + 1).NE.Northing)
                DD = Val(Mid(Ha(CurrentIndex + 1).Azimuth, 1, 3)) + 180
                MM = Val(Mid(Ha(CurrentIndex + 1).Azimuth, 5, 2))
                ss = Val(Mid(Ha(CurrentIndex + 1).Azimuth, 8, 6))
                amzz = cdms(DD, MM, ss)
                WW = -woffset
           If pstaa = 0 Then
        If WW = 0 Then
            East = xx
            North = yy
             Azimuth = amzz - 180
       Else
            East = tx(xx, yy, amzz + 90, 0, WW, 0)
            North = ty(xx, yy, amzz + 90, 0, WW, 0)
              Azimuth = amzz - 180
       End If
            Else
                RR = -Val(Ha(CurrentIndex - 1).RadiusCurveType) * LR
                lss = Val(Ha(CurrentIndex).length)
                East = _
                    sx(xx, yy, astaa, pstaa, RR, lss, WW, amzz, Ha(CurrentIndex).RadiusCurveType)
                North = _
                    sy(xx, yy, astaa, pstaa, RR, lss, WW, amzz, Ha(CurrentIndex).RadiusCurveType)
              Azimuth = sa(astaa, pstaa, RR, lss, amzz, Ha(CurrentIndex).RadiusCurveType) - 180
            End If
        End If
    Case Else
    End Select
End Sub

Private Sub UserForm_Terminate()
'Open ProgramPath + "\ini\chmark.ini" For Output As #1
'    Print #1, ComboBox3.Text
'    Print #1, ComboBox4.Text
'    Print #1, ComboBox8.Text
'    Print #1, ComboBox6.Text
'
'    Print #1, TextBox5.Text
'    Print #1, TextBox6.Text
'    Print #1, TextBox7.Text
'    Print #1, TextBox8.Text
'    Print #1, TextBox9.Text
'    Print #1, TextBox10.Text
'    Print #1, TextBox11.Text
'
'    Print #1, CheckBox1.Value
'    Print #1, CheckBox2.Value
'    Print #1, CheckBox3.Value
'    Print #1, CheckBox4.Value
'
'Close #1

    SaveSetting "AlignmentTools", "ChainageMarkForm", "CBText4", ComboBox4.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "CBText5", ComboBox8.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "CBText7", ComboRoute.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "TBText5", TextBox5.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "TBText6", TextBox6.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "TBText7", TextBox7.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "TBText8", TextBox8.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "TBText9", TextBox9.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "TBText10", TextBox10.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "TBText11", TextBox11.Text
    SaveSetting "AlignmentTools", "ChainageMarkForm", "CBValue1", CheckBox1.Value
    SaveSetting "AlignmentTools", "ChainageMarkForm", "CBValue2", CheckBox2.Value
    SaveSetting "AlignmentTools", "ChainageMarkForm", "CBValue3", CheckBox3.Value
    SaveSetting "AlignmentTools", "ChainageMarkForm", "CBValue4", CheckBox4.Value
    SaveSetting "AlignmentTools", "ChainageMarkForm", "OBValue1", OptionButton1.Value
    SaveSetting "AlignmentTools", "ChainageMarkForm", "OBValue2", OptionButton2.Value

    SaveSetting "AlignmentTools", "PrjALD", ComboBox5.Text, ComboBox3.Text
    SaveSetting "AlignmentTools", "PrjVALD", ComboBox5.Text, ComboBox6.Text
    SaveSetting "AlignmentTools", "PrjName", "PrjName", ComboBox5.Text
End Sub

Private Sub CommandButton13_Click()
Dim attref As AcadAttributeReference
Dim attribs As Variant
doexchange = False
    frmChainageMark.Hide
    zcenter(2) = 0
    For a = 0 To HAQuantity - 1
    If Len(Trim(Ha(a).Chainage)) <> 0 Then
    TextHeight = TextBox7.Value
        
'    Open mypath + "TrackName.ALD" For Random As #1 Len = Len(tn)
'    Do
'        Get #1, , tn
'        If tn.Index = UCase(Mid(ComboBox3.Text, 1, 4)) Then
'        notext = Trim(tn.Name1)
'        Exit Do
'        End If
'    Loop Until EOF(1)
'    Close #1
    
notext = Mid(ComboBox3.Text, 2, 3)
    
    zcenter(0) = Val(Ha(a).NE.Easting)
    zcenter(1) = Val(Ha(a).NE.Northing)
    Set doc = ThisDrawing.Application.ActiveDocument
    AcadApplication.ZoomCenter zcenter, 50
    Set anobj1 = ThisDrawing.ModelSpace.AddCircle(zcenter, 0.5)
    anobj1.color = acRed
Again:
    On Error GoTo continue
    ThisDrawing.SelectionSets.Item("Layer0").Delete
continue:
        Set sset = ThisDrawing.SelectionSets.Add("Layer0")
        sset.SelectOnScreen
    If Err <> 0 Then
'        GoTo again
    Else
restyle:
    
    
    If notext = "HSRM" Then
     notext = "HSR"
    End If
    
'    Call ChainageMark(HA(a).TSC + " ", Val(HA(a).Chainage), notext, 0, UNOffset, stylec, styled, TextHeight)
If sset.Count = 0 Then GoTo skiptonext
    Set anObj = sset.Item(0)
                DD = Val(Mid(Ha(a).Azimuth, 1, 3))
                MM = Val(Mid(Ha(a).Azimuth, 5, 2))
                ss = Val(Mid(Ha(a).Azimuth, 8, 6))
                insangle = WorksheetFunction.Radians(90 - cdms(DD, MM, ss) + stylec * 90)
     attribs = anObj.GetAttributes
            Set attref = attribs(0)
           attref.TextString = Mid(Ha(a).Azimuth, 1, 3) + "%%d" + Mid(Ha(a).Azimuth, 5, 2) + Chr(39) + Mid(Ha(a).Azimuth, 8, 6) + Chr(34)
            Set attref = attribs(1)
           attref.TextString = Format(Val(Ha(a).NE.Easting), "0.00000")
            Set attref = attribs(2)
           attref.TextString = Format(Val(Ha(a).NE.Northing), "0.00000")
            Set attref = attribs(3)
           attref.TextString = Ha(a).TSC + " " + Format(Val(Ha(a).Chainage), "0+000.00000")
           If a > 0 Then
            Set attref = attribs(4)
           attref.TextString = "LC=" + Format(Val(Ha(a - 1).length), "0.00000")
            
         

           If IsNumeric(Ha(a - 1).RadiusCurveType) Then
        judg = caldms(Ha(a).Azimuth) - caldms(Ha(a - 1).Azimuth)
        If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
            RR = -Val(Ha(a - 1).RadiusCurveType)
        Else
            RR = Val(Ha(a - 1).RadiusCurveType)
        End If
            Set attref = attribs(5)
            If Mid(attref.TextString, 1, 1) <> "R" Then doexchange = True
           attref.TextString = "R=" + Trim(str(RR))
           Else
            Set attref = attribs(5)
             If attref.TextString <> Ha(a - 1).RadiusCurveType Then doexchange = True
          attref.TextString = Ha(a - 1).RadiusCurveType
           End If
           Else
           
            Set attref = attribs(4)
           attref.TextString = ""
            Set attref = attribs(5)
           attref.TextString = ""
           
           End If
           If Trim(Ha(a).length) <> "" Then
            Set attref = attribs(7)
           attref.TextString = "LC=" + Format(Val(Ha(a).length), "0.00000")
           If IsNumeric(Ha(a).RadiusCurveType) Then
        judg = caldms(Ha(a + 1).Azimuth) - caldms(Ha(a).Azimuth)
        If (judg < 0 And Abs(judg) < 180) Or judg > 180 Then
            RR = -Val(Ha(a).RadiusCurveType)
        Else
            RR = Val(Ha(a).RadiusCurveType)
        End If
            Set attref = attribs(8)
            If Mid(attref.TextString, 1, 1) <> "R" Then doexchange = True
           attref.TextString = "R=" + Trim(str(RR))
           Else
            Set attref = attribs(8)
             If attref.TextString <> Ha(a).RadiusCurveType Then doexchange = True
           attref.TextString = Ha(a).RadiusCurveType
           End If
           Else
           
            Set attref = attribs(7)
           attref.TextString = ""
            Set attref = attribs(8)
           attref.TextString = ""
           
           End If
            Set attref = attribs(6)
           attref.TextString = notext
          
    End If
    End If
    If doexchange Then
            Set attref = attribs(4)
           tempstr1 = attref.TextString
            Set attref = attribs(5)
           tempstr2 = attref.TextString
            Set attref = attribs(7)
           tempstr3 = attref.TextString
            Set attref = attribs(8)
           tempstr4 = attref.TextString
            Set attref = attribs(4)
           attref.TextString = tempstr3
            Set attref = attribs(5)
           attref.TextString = tempstr4
            Set attref = attribs(7)
           attref.TextString = tempstr1
            Set attref = attribs(8)
           attref.TextString = tempstr2
    doexchange = False
    End If
    
    anobj1.Erase
skiptonext:
    Next
    Unload Me
End Sub

Public Sub CopyBlock(fname As String, bname As String)
'MsgBox "Ok, VATree not exist, Copy block Starting..."
Set oDbx = GetInterfaceObject("ObjectDBX.AxDbDocument.19")
oDbx.Open fname
Dim oBlocks As AcadBlocks
Dim oBlock As AcadBlock
Dim copyVar(0) As AcadBlock
Set oBlocks = oDbx.Blocks
Set oBlock = oBlocks.Item(bname)
Set copyVar(0) = oBlock

On Error GoTo HoustonWeHaveAProblem

Dim idPairs As Variant
Dim copyObj As Variant
copyObj = oDbx.CopyObjects(copyVar, ThisDrawing.Blocks, idPairs)
Set oDbx = Nothing

HoustonWeHaveAProblem:
If Err.Number <> 0 Then
MsgBox "ObjectDBX CopyObjects method objects failed." & vbCr & Err.Number & " " & _
Err.Description, vbCritical
End If

End Sub
