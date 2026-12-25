Global ProgramPath As String

Public Type Pt3D
    x As Double
    y As Double
    z As Double
End Type

Public Type Coordinates
    Easting As String * 16
    Northing As String * 17
End Type

Public Type AlignmentData
    Plat As String * 3
    UpDown As String * 1
    TSC As String * 2
    NE As Coordinates
    Chainage As String * 15
    ContinuousChainage As String * 15
    Azimuth As String * 13
    length As String * 15
    RadiusCurveType As String * 8
    CircularCurveNo As String * 9
    Cant As Double
    GaugeWidenning As Double
    SpeedLimit As Double
    Text1 As String * 25    'Spare 1
    Text2 As String * 25    'Spare 2
    Real1 As Double         'Spare 3
    Real2 As Double         'Spare 4
End Type


Public Type ElementData
    TSC As String * 1
    StartNE As Coordinates
    EndNE As Coordinates
    StartAzimuth As String * 13
    EndAzimuth As String * 13
    length As String * 15
    RadiusCurveType As String * 8
End Type

Public Type VerticalAlignment
    Plat As String * 3
    UpDown As String * 1
    Chainage As String * 15
    Elevation As String * 10
    Grade As String * 10
    KValue As String * 15
    eli As String * 10
    LVC As String * 10
    mo As String * 10
End Type
