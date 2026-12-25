' Version 1.02
' ROC 91.07.26 (2002-07-26): added half-sine transition handling (sx, sy).
' ROC 101.12.12 (2012-12-12): added cubic parabola handling (sx, sy).
' Revised against TransitionCurveLiteratureReferences.md: PARABOLI and CUBICECI corrected, kernel SpiralLocal/SpiralRadius added.
' True = half sine by numerical integration of the exact heading (recommended), False = closed form of the literature (1/R^3 order)
Private Const TC_HALFSINE_EXACT As Boolean = True

'RECTANGULAR TO POLAR R
Function rtopr(x, y)
rtopr = Sqr(x ^ 2 + y ^ 2)
End Function

'RECTANGULAR TO POLAR A
Function rtopa(x, y)
If x = 0 Then
    If y > 0 Then
    rtopa = 90
    Else
    rtopa = 270
    End If
Else
If x > 0 And x <> 0 Then
    If y > 0 Then
        rtopa = WorksheetFunction.Degrees(Atn(y / x))
    Else
        rtopa = WorksheetFunction.Degrees(Atn(y / x)) + 360
    End If
Else
    If y > 0 Then
        rtopa = WorksheetFunction.Degrees(Atn(y / x)) + 180
    Else
        rtopa = WorksheetFunction.Degrees(Atn(y / x)) + 180
    End If
End If
End If
End Function
' POLAR TO RECTANGULAR x
Function PTORX(R, SITA)
    PTORX = R * Cos(WorksheetFunction.Radians(SITA))
End Function

' POLAR TO RECTANGULAR Y
Function PTORY(R, SITA)
    PTORY = R * Sin(WorksheetFunction.Radians(SITA))
End Function

Function tx(x, y, amz, Asta, Psta, w)
    L = Psta - Asta
    R = rtopr(L, w)
    Angle = amz + rtopa(L, w)
    X1 = PTORX(R, polar(Angle))
    tx = x + X1
End Function

Function ty(x, y, amz, Asta, Psta, w)
    L = Psta - Asta
    R = rtopr(L, w)
    Angle = amz + rtopa(L, w)
    Y1 = PTORY(R, polar(Angle))
    ty = y + Y1
End Function

Function tp(xa, ya, Angle, Asta, x, y)
    R1 = rtopr(x - xa, y - ya)
    SITA = rtopa(x - xa, y - ya)
    L = PTORX(R1, normal(amz(SITA) - Angle))
    tp = L + Asta
End Function

Function tw(xa, ya, Angle, Asta, x, y)
    R1 = rtopr(x - xa, y - ya)
    SITA = rtopa(x - xa, y - ya)
    tw = PTORY(R1, normal(amz(SITA) - Angle))
End Function

Function amz(Angle)
    amz = ((90 - Angle) / 360 - Int((90 - Angle) / 360)) * 360
End Function

Function polar(Angle)
    polar = ((90 - Angle) / 360 - Int((90 - Angle) / 360)) * 360
End Function

Function normal(Angle)
    normal = (Angle / 360 - Int(Angle / 360)) * 360
End Function

Function Asp(Asta, R, LS, Alfa, XS, YS, x, y, TRANSITIONTYPE)
    Alfa = normal(Alfa + 180)
    Asp = Asta - sp(0, -R, LS, Alfa, XS, YS, x, y, TRANSITIONTYPE)
End Function
Function AsW(Asta, R, LS, Alfa, XS, YS, x, y, TRANSITIONTYPE)
    Alfa = normal(Alfa + 180)
    AsW = sw(0, -R, LS, Alfa, XS, YS, x, y, TRANSITIONTYPE)
End Function
Function sp(Asta, R, LS, Alfa, XS, YS, x, y, TRANSITIONTYPE)
Select Case NormTransType(TRANSITIONTYPE)
Case "SPIRALXXX"
    a = Sqr(Abs(R) * LS) * R / Abs(R)
    m09 = rtopr(x - XS, y - YS)
    m00 = WorksheetFunction.Radians(amz(rtopa(x - XS, y - YS)) - (Alfa))
    m08 = m09
    countno = 0
Label1:
    m1f = a
    m18 = (m08 / m1f) ^ 2 / 2
    m19 = m18 * m1f / Abs(m1f)
    m1f = m19
    m21 = 1 - m18 ^ 2 / 10 + m18 ^ 4 / 216 - m18 ^ 6 / 9360
    m22 = (1 / 3 - m18 ^ 2 / 42 + m18 ^ 4 / 1320) * m19
    m19 = (m09 * (Cos(m00) + Sin(m00) * Tan(m1f))) / (m21 + m22 * Tan(m1f))
    h = -(Abs(m19 - m08) - 10 ^ -5)
    If h >= 0 Then
        GoTo Label2
    Else
        g = Abs(m19) - Abs(a) * 1.2
        If g >= 0 Then
            GoTo Label4
        Else
            m08 = m19
            countno = countno + 1
            If countno < 100 Then
            GoTo Label1
            Else
                m19 = 300000
                GoTo Label2
            End If
        End If
    End If
Label4:
    m08 = (m19 + m08) / 2
    countno = countno + 1
    If countno < 100 Then
        GoTo Label1
    Else
        m19 = 300000
    End If
Label2:
Case "HALFSINE", "PARABOLI", "CUBICJPN", "CUBICECI", "SPIRAL"
    p1 = tp(XS, YS, Alfa + 90, 0, x, y) 'Compare with the normal at the start point
    w1 = tw(XS, YS, Alfa + 90, 0, x, y)
    
    If w1 > 0 Then
        sp = 300000
        Exit Function
    End If
    
    XS1 = sx(XS, YS, 0, LS, R, LS, 0, Alfa, TRANSITIONTYPE) 'Compare with the normal at the end point
    YS1 = sy(XS, YS, 0, LS, R, LS, 0, Alfa, TRANSITIONTYPE)
    Alfas = sa(0, LS, R, LS, Alfa, TRANSITIONTYPE)
    
    p2 = tp(XS1, YS1, Alfas + 90, 0, x, y)
    w2 = tw(XS1, YS1, Alfas + 90, 0, x, y)
    
    If w2 < 0 Then
        sp = 300000
        Exit Function
    End If
    LSA = (Abs(w1) + Abs(w2)) 'Fan-shaped enlargement or reduction of the normal distance between start and end points.
    lens1 = w1 * LS / LSA
iterCount = 0
Do
    X1 = sx(XS, YS, Asta, Asta - lens1, R, LS, 0, Alfa, TRANSITIONTYPE)
    Y1 = sy(XS, YS, Asta, Asta - lens1, R, LS, 0, Alfa, TRANSITIONTYPE)
    a1 = sa(Asta, Asta - lens1, R, LS, Alfa, TRANSITIONTYPE)
    
    p1 = tp(X1, Y1, a1 + 90, 0, x, y)
    w1 = tw(X1, Y1, a1 + 90, 0, x, y)
    
    
    lens1 = lens1 + w1 * LS / LSA 'On KRTC YT01/Y12, w1 was found not to converge because Abs(w1) + Abs(w2) introduces fan-shaped enlargement or reduction, so w1 is adjusted proportionally.
    iterCount = iterCount + 1
Loop Until Abs(w1) <= 0.000001 Or iterCount >= 200
If Abs(w1) > 0.000001 Then sp = 300000: Exit Function
m19 = -lens1




Case Else

MsgBox "Wrong input data"

End Select
    sp = m19 + Asta
End Function

Function sw(Asta, R, LS, Alfa, XS, YS, x, y, TRANSITIONTYPE)
Select Case NormTransType(TRANSITIONTYPE)
Case "SPIRALXXX"
    a = Sqr(Abs(R) * LS) * R / Abs(R)
    m09 = rtopr(x - XS, y - YS)
    m00 = WorksheetFunction.Radians(amz(rtopa(x - XS, y - YS)) - (Alfa))
    m08 = m09
    countno = 0
Label1:
    m18 = (m08 / a) ^ 2 / 2
    m19 = m18 * a / Abs(a)
    m1f = m19
    m21 = 1 - m18 ^ 2 / 10 + m18 ^ 4 / 216 - m18 ^ 6 / 9360
    m22 = (1 / 3 - m18 ^ 2 / 42 + m18 ^ 4 / 1320) * m19
    m19 = (m09 * (Cos(m00) + Sin(m00) * Tan(m1f))) / (m21 + m22 * Tan(m1f))
    h = -(Abs(m19 - m08) - 10 ^ -5)
    If h >= 0 Then
        GoTo Label2
    Else
        g = Abs(m19) - Abs(a) * 1.2
        If g >= 0 Then
            countno = countno + 1
            If countno < 100 Then
            GoTo Label1
            Else
                m19 = 300000
                GoTo Label2
            End If
        Else
            m08 = m19
            GoTo Label1
        End If
    End If
Label4:
    m08 = (m19 + m08) / 2
            countno = countno + 1
            If countno < 100 Then
            GoTo Label1
            Else
                m19 = 300000
                GoTo Label2
            End If
Label2:
    sw = (m09 * Sin(m00) - m19 * m22) / Cos(m1f)
Case "HALFSINE", "PARABOLI", "CUBICJPN", "CUBICECI", "SPIRAL"
    p1 = tp(XS, YS, Alfa + 90, 0, x, y) 'Compare with the normal at the start point
    w1 = tw(XS, YS, Alfa + 90, 0, x, y)
    
    If w1 > 0 Then
        sw = p1
        Exit Function
    End If
    
    XS1 = sx(XS, YS, 0, LS, R, LS, 0, Alfa, TRANSITIONTYPE) 'Compare with the normal at the end point
    YS1 = sy(XS, YS, 0, LS, R, LS, 0, Alfa, TRANSITIONTYPE)
    Alfas = sa(0, LS, R, LS, Alfa, TRANSITIONTYPE)
    
    p2 = tp(XS1, YS1, Alfas + 90, 0, x, y)
    w2 = tw(XS1, YS1, Alfas + 90, 0, x, y)
    
    If w2 < 0 Then
        sw = p2
        Exit Function
    End If
    
    LSA = (Abs(w1) + Abs(w2)) 'Fan-shaped enlargement or reduction of the normal distance between start and end points.
    lens1 = w1 * LS / LSA
iterCount = 0
Do
    X1 = sx(XS, YS, Asta, Asta - lens1, R, LS, 0, Alfa, TRANSITIONTYPE)
    Y1 = sy(XS, YS, Asta, Asta - lens1, R, LS, 0, Alfa, TRANSITIONTYPE)
    a1 = sa(Asta, Asta - lens1, R, LS, Alfa, TRANSITIONTYPE)
    
    p1 = tp(X1, Y1, a1 + 90, 0, x, y)
    w1 = tw(X1, Y1, a1 + 90, 0, x, y)
    
    lens1 = lens1 + w1 * LS / LSA 'On KRTC YT01/Y12, w1 was found not to converge because Abs(w1) + Abs(w2) introduces fan-shaped enlargement or reduction, so w1 is adjusted proportionally.
    iterCount = iterCount + 1
Loop Until Abs(w1) <= 0.000001 Or iterCount >= 200
sw = p1



Case Else
MsgBox "Wrong input data"

End Select
End Function

Function Asx(XS, YS, Asta, Psta, R, LS, w, Angle, TRANSITIONTYPE)
    Psta = Asta - Psta
    Asta = 0
    Angle = normal(Angle + 180)
    Asx = sx(XS, YS, Asta, Psta, -R, LS, w, Angle, TRANSITIONTYPE)
End Function
Function AsY(XS, YS, Asta, Psta, R, LS, w, Angle, TRANSITIONTYPE)
    Psta = Asta - Psta
    Asta = 0
    Angle = normal(Angle + 180)
    AsY = sy(XS, YS, Asta, Psta, -R, LS, w, Angle, TRANSITIONTYPE)
End Function
Function AsA(XS, YS, Asta, Psta, R, LS, w, Angle, TRANSITIONTYPE)
    AsA = sa(Asta, Psta, -R, LS, Angle, TRANSITIONTYPE)
End Function

'==============================================================================
' Transition curve kernel  (formulas: TransitionCurveLiteratureReferences.md)
'   SPIRAL    clothoid        kappa = s/(|R| LS)        theta = L^2/(2|R| LS), series of x,y to theta^8
'   HALFSINE  half sine       kappa = (1-cos(pi s/LS))/(2R)   closed form (to the 1/R^3 order)
'   PARABOLI  cubic parabola  y = x^3/(6 R XB),  XB = LS - LS^3/(40 R^2),  x = L - L^5/(40 R^2 LS^2)
'   CUBICJPN  Japanese cubic  x = L*10/(10+tan^2),  y = x^3/(6 R BigX)
'   CUBICECI  CECI cubic      y = x^3/(6 R LS),  l(x) = x(1 + t^2/10 - t^4/72 + t^6/208), t = x^2/(2 R LS)
' PARABOLA is accepted as an alias of PARABOLI.  L = arc length from the tangent point,
' R = signed end radius, LS = spiral length.  theta = tangent angle in radians (sign of R).
'==============================================================================
Public Function NormTransType(ByVal tt As String) As String
    tt = UCase$(Trim$(tt))
    If tt = "PARABOLA" Then tt = "PARABOLI"
    NormTransType = tt
End Function

Public Sub SpiralLocal(ByVal tt As String, ByVal L As Double, ByVal R As Double, ByVal LS As Double, _
                       ByRef x As Double, ByRef y As Double, ByRef theta As Double)
    Dim b As Double, la As Double, Ba As Double, th As Double, t As Double
    Dim xc As Double, aa As Double, neg As Boolean
    Static warned As Boolean
    Const TC_PI As Double = 3.14159265358979
    tt = NormTransType(tt)
    x = L: y = 0: theta = 0
    If R = 0 Or LS = 0 Then Exit Sub
    Select Case tt
    Case "SPIRAL"
        th = Sgn(R) * L * L / (2 * Abs(R) * LS)
        t = th * th
        x = L * (1 - t / 10 + t * t / 216 - t * t * t / 9360 + t * t * t * t / 685440)
        y = L * th * (1 / 3 - t / 42 + t * t / 1320 - t * t * t / 75600)
        theta = th
    Case "HALFSINE"
        If TC_HALFSINE_EXACT Then
            HalfSineXY L, R, LS, x, y
            theta = (L - LS / TC_PI * Sin(TC_PI * L / LS)) / (2 * R)
            Exit Sub
        End If
        b = 1 / (2 * R)                       ' closed form of the literature (valid to the 1/R^3 order only)
        la = TC_PI / LS
        Ba = la * L
        x = L - b ^ 2 * (2 * Ba ^ 3 - 12 * Sin(Ba) + 12 * Ba * Cos(Ba) - 3 * Cos(Ba) * Sin(Ba) + 3 * Ba) / 12 / la ^ 3
        y = b * (L ^ 2 + 2 * (Cos(Ba) - 1) / la ^ 2) / 2 - b ^ 3 * (3 * Ba ^ 4 + 36 * Ba ^ 2 * Cos(Ba) - 60 * Cos(Ba) - 72 * Ba * Sin(Ba) - 18 * Ba * Cos(Ba) * Sin(Ba) + 9 * Ba ^ 2 - 9 * (Cos(Ba)) ^ 2 - 4 * (Cos(Ba)) ^ 3 + 73) / 72 / la ^ 4
        theta = b * (L - LS / TC_PI * Sin(Ba))
    Case "PARABOLI", "CUBICJPN", "CUBICECI"
        neg = (L < 0)
        If neg Then L = -L
        CubicXA tt, L, R, LS, xc, aa
        x = xc
        y = xc ^ 3 / (6 * R * aa)
        theta = Sgn(R) * Atn(xc * xc / (2 * Abs(R) * aa))
        If neg Then x = -x: y = -y: theta = -theta
    Case Else
        If Not warned Then warned = True: MsgBox "Wrong input data"
    End Select
End Sub

' Half sine: x = Int cos(theta) ds, y = Int sin(theta) ds with the exact theta(s); composite 5-point Gauss-Legendre.
' (the closed form of the literature stops at 1/R^3: 0.4 mm at LS/R = 0.35, 1.7 mm at 0.5, 27 mm at 1.0)
Private Sub HalfSineXY(ByVal L As Double, ByVal R As Double, ByVal LS As Double, ByRef x As Double, ByRef y As Double)
    Const TC_PI As Double = 3.14159265358979
    Const N As Long = 8
    Dim gx As Variant, gw As Variant, i As Long, j As Long, h As Double, xm As Double, s As Double, th As Double
    gx = Array(0#, -0.538469310105683, 0.538469310105683, -0.906179845938664, 0.906179845938664)
    gw = Array(0.568888888888889, 0.478628670499366, 0.478628670499366, 0.236926885056189, 0.236926885056189)
    h = L / N
    x = 0: y = 0
    For i = 0 To N - 1
        xm = (i + 0.5) * h
        For j = 0 To 4
            s = xm + gx(j) * h / 2
            th = (s - LS / TC_PI * Sin(TC_PI * s / LS)) / (2 * R)
            x = x + gw(j) * h / 2 * Cos(th)
            y = y + gw(j) * h / 2 * Sin(th)
        Next j
    Next i
End Sub

' abscissa x (tangent direction) at arc length L and the cubic parameter A (y = x^3/(6 R A))
Private Sub CubicXA(ByVal tt As String, ByVal L As Double, ByVal R As Double, ByVal LS As Double, _
                    ByRef x As Double, ByRef A As Double)
    Dim t As Double, xn As Double, i As Long
    Select Case tt
    Case "PARABOLI"
        A = LS - LS ^ 3 / (40 * R ^ 2)
        x = L - L ^ 5 / (40 * R ^ 2 * LS ^ 2)
    Case "CUBICJPN"
        A = BIGFXJPN(LS, R)
        x = FXJPN(A, L, R)
    Case Else                       ' CUBICECI : fixed point inverse of l(x)
        A = LS
        x = L
        For i = 1 To 60
            t = x * x / (2 * Abs(R) * LS)
            xn = L / (1 + t * t / 10 - t ^ 4 / 72 + t ^ 6 / 208)
            If Abs(xn - x) < 0.0000000001 Then x = xn: Exit For
            x = xn
        Next i
    End Select
End Sub

Public Function SpiralTheta(tt, L, R, LS) As Double
    Dim x As Double, y As Double, th As Double
    SpiralLocal CStr(tt), CDbl(L), CDbl(R), CDbl(LS), x, y, th
    SpiralTheta = th
End Function

' Radius of curvature (positive) at arc length L from the tangent end of the spiral:  1 / kappa(L)
'   cubic types: kappa = y''/(1+y'^2)^1.5 at x(L)  (end radius is slightly larger than R by (1+tan^2)^1.5)
Public Function SpiralRadius(tt, L, R, LS) As Double
    Dim k As Double, x As Double, A As Double, t As Double, s As String
    Const TC_PI As Double = 3.14159265358979
    SpiralRadius = 1E+30
    If R = 0 Or LS = 0 Or L = 0 Then Exit Function
    s = NormTransType(CStr(tt))
    Select Case s
    Case "HALFSINE"
        k = (1 - Cos(TC_PI * L / LS)) / (2 * Abs(R))
    Case "PARABOLI", "CUBICJPN", "CUBICECI"
        CubicXA s, Abs(CDbl(L)), CDbl(R), CDbl(LS), x, A
        t = x * x / (2 * Abs(R) * A)
        k = (x / (Abs(R) * A)) / (1 + t * t) ^ 1.5
    Case Else                       ' SPIRAL
        k = Abs(L) / (Abs(R) * LS)
    End Select
    If k > 0 Then SpiralRadius = 1 / k
End Function

Function sx(XS, YS, Asta, Psta, R, LS, w, Angle, TRANSITIONTYPE)
    Dim x As Double, y As Double, SITA As Double
    SpiralLocal CStr(TRANSITIONTYPE), CDbl(Psta - Asta), CDbl(R), CDbl(LS), x, y, SITA
    X1 = x - w * Sin(SITA)
    Y1 = y + w * Cos(SITA)
    R1 = rtopr(X1, Y1)
    S1 = rtopa(X1, Y1)
    X2 = PTORX(R1, polar(S1 + Angle))
    sx = XS + X2
End Function

Function sy(XS, YS, Asta, Psta, R, LS, w, Angle, TRANSITIONTYPE)
    Dim x As Double, y As Double, SITA As Double
    SpiralLocal CStr(TRANSITIONTYPE), CDbl(Psta - Asta), CDbl(R), CDbl(LS), x, y, SITA
    X1 = x - w * Sin(SITA)
    Y1 = y + w * Cos(SITA)
    R1 = rtopr(X1, Y1)
    S1 = rtopa(X1, Y1)
    Y2 = PTORY(R1, polar(S1 + Angle))
    sy = YS + Y2
End Function

Function sa(Asta, Psta, R, LS, Angle, TRANSITIONTYPE)
    Dim x As Double, y As Double, SITA As Double
    SpiralLocal CStr(TRANSITIONTYPE), CDbl(Psta - Asta), CDbl(R), CDbl(LS), x, y, SITA
    sa = Angle + WorksheetFunction.Degrees(SITA)
End Function

' Japanese cubic: x for arc length L (bisection on x = L*10/(10+(x^2/(2 R BigX))^2), x lies in [0, L])
Function FXJPN(BigX, L, R)
    Dim a As Double, b As Double, c As Double, Fa As Double, Fc As Double
    If L = 0 Then FXJPN = 0#: Exit Function
    a = 0
    b = Abs(L)
    Do While Abs(a - b) > 0.000001
        c = (a + b) / 2
        Fa = a - L * (10# / (10 + (a ^ 2 / (2 * R * BigX)) ^ 2))
        Fc = c - L * (10# / (10 + (c ^ 2 / (2 * R * BigX)) ^ 2))
        If Fa * Fc > 0 Then
            a = c
        Else
            b = c
        End If
    Loop
    FXJPN = (a + b) / 2
End Function

' Japanese cubic: BigX = x at the spiral end (x lies in [0, LS])
Function BIGFXJPN(LS, R)
    Dim a As Double, b As Double, c As Double, Fa As Double, Fc As Double
    a = 0
    b = LS
    Do While Abs(a - b) > 0.000001
        c = (a + b) / 2
        Fa = a - LS * (10# / (10 + (a / (2 * R)) ^ 2))
        Fc = c - LS * (10# / (10 + (c / (2 * R)) ^ 2))
        If Fa * Fc > 0 Then
            a = c
        Else
            b = c
        End If
    Loop
    BIGFXJPN = (a + b) / 2
End Function

Function CX(XC, YC, Asta, ALFAC, R, Psta, w)
    ALFAP = ALFAC - 90 * R / Abs(R)
    X2 = XC + PTORX(-Abs(R), polar(ALFAP))
    Y2 = YC + PTORY(-Abs(R), polar(ALFAP))
    L = Psta - Asta
    R1 = Abs(R - w)
    SITA1 = WorksheetFunction.Degrees(L / R)
    ALFAPP = SITA1 + ALFAP
    X1 = PTORX(R1, polar(ALFAPP))
    Y1 = PTORY(R1, polar(ALFAPP))
    CX = X1 + X2
End Function

Function CY(XC, YC, Asta, ALFAC, R, Psta, w)
    ALFAP = ALFAC - 90 * R / Abs(R)
    X2 = XC + PTORX(-Abs(R), polar(ALFAP))
    Y2 = YC + PTORY(-Abs(R), polar(ALFAP))
    L = Psta - Asta
    R1 = Abs(R - w)
    SITA1 = WorksheetFunction.Degrees(L / R)
    ALFAPP = SITA1 + ALFAP
    X1 = PTORX(R1, polar(ALFAPP))
    Y1 = PTORY(R1, polar(ALFAPP))
    CY = Y1 + Y2
End Function

Function CA(XC, YC, Asta, ALFAC, R, Psta, w)
    ALFAP = ALFAC - 90 * R / Abs(R)
    L = Psta - Asta
    R1 = Abs(R - w)
    SITA1 = WorksheetFunction.Degrees(L / R)
    ALFAPP = SITA1 + ALFAP
    X1 = PTORX(R1, polar(ALFAPP))
    Y1 = PTORY(R1, polar(ALFAPP))
    
    CA = ALFAC + Abs(SITA1) * R / Abs(R)
End Function

Function CP(XC, YC, Asta, ALFAC, R, x, y)
    ALFAP = ALFAC - 90 * R / Abs(R)
    X2 = XC + PTORX(-Abs(R), polar(ALFAP))
    Y2 = YC + PTORY(-Abs(R), polar(ALFAP))
    X1 = x - X2
    Y1 = y - Y2
    R1 = rtopr(X1, Y1)
    ALFAPP = amz(rtopa(X1, Y1))
    SITA = ALFAPP - ALFAP
    If R * SITA >= 0 Then
        L = R * WorksheetFunction.Radians(SITA)
    Else
        L = (R * SITA + Abs(R) * 360) * WorksheetFunction.PI() / 180
    End If
    CP = L + Asta
End Function

Function CW(XC, YC, Asta, ALFAC, R, x, y)
    ALFAP = ALFAC - 90 * R / Abs(R)
    X2 = XC + PTORX(-Abs(R), polar(ALFAP))
    Y2 = YC + PTORY(-Abs(R), polar(ALFAP))
    X1 = x - X2
    Y1 = y - Y2
    R1 = rtopr(X1, Y1)
    CW = R - R1 * R / Abs(R)
End Function

Function cdms(d, m, S)
    cdms = d + m / 60 + S / 3600
End Function

Function dms(Angle)
    deg = Int(Angle)
    minu = Int((Angle - deg) * 60)
    sec = ((Angle - deg) * 60 - minu) * 60
    dms = Format(str(deg), "000") + "-" + Format(str(minu), "00") + "-" + Format(str(sec), "00.000")
End Function

Function cstrd(strdms)
    MyPos = InStr(strdms, ChrW(176))
    cstrd = Val(Left(strdms, MyPos - 1))
End Function

Function cstrm(strdms)
    dpos = InStr(strdms, ChrW(176))
    mpos = InStr(strdms, "'")
    cstrm = Val(Right(Left(strdms, mpos - 1), mpos - dpos - 1))
End Function

Function cstrs(strdms)
    mpos = InStr(strdms, "'")
    spos = InStr(strdms, """")
    cstrs = Val(Right(Left(strdms, spos - 1), spos - mpos - 1))
End Function

Function SYVL(Asta, S1, S2, eli, LVC, Psta)
    x = Psta - Asta
    SYVL = eli - LVC * (S1 / 100) / 2 + (S1 / 100) * x - ((S1 / 100) - (S2 / 100)) * x ^ 2 / (2 * LVC)
End Function

Function TVL(Asta, S, eli, Psta)
    TVL = (Psta - Asta) * S / 100 + eli
End Function

Function caldms(ddd)
caldms = Mid(ddd, 1, 3) / 1 + Mid(ddd, 5, 2) / 60 + Mid(ddd, 8, 6) / 3600
End Function

Function TVg(S)
    TVg = S / 100
End Function

Function SYVg(Asta, S1, S2, LVC, Psta)
    x = Psta - Asta
    SYVg = (S1 + (S2 - S1) / LVC * x) / 100
End Function

'Function for calculation of Left or Right hand turn, 3 points fuction
Function LeftRight3P(X1, Y1, X2, Y2, X3, Y3) As Integer
    UX = X2 - X1
    UY = Y2 - Y1
    VX = X3 - X2
    VY = Y3 - Y2
    LeftRight3P = -Sgn(UX * VY - UY * VX)
End Function

'Function for calculation of Left or Right hand turn, 2P 1A fuction
Function LeftRight2P1A(X1, Y1, X2, Y2, Angle) As Integer
    LeftRight2P1A = Sgn(tw(X1, Y1, Angle, X2, Y2))
End Function

Function AngleofTwoAmz(Amz1 As Double, Amz2 As Double) As Double
    UX = Sin(WorksheetFunction.Radians(Amz1))
    UY = Cos(WorksheetFunction.Radians(Amz1))
    VX = Sin(WorksheetFunction.Radians(Amz2))
    VY = Cos(WorksheetFunction.Radians(Amz2))
    AngleofTwoAmz = WorksheetFunction.Degrees(WorksheetFunction.Acos(UX * VX + UY * VY))
End Function

Function LeftRightofTwoAmz(Amz1 As Double, Amz2 As Double) As Integer
    UX = Sin(WorksheetFunction.Radians(Amz1))
    UY = Cos(WorksheetFunction.Radians(Amz1))
    VX = Sin(WorksheetFunction.Radians(Amz2))
    VY = Cos(WorksheetFunction.Radians(Amz2))
    LeftRightofTwoAmz = -Sgn(UX * VY - UY * VX)
End Function

Function LeftRightByAzimuth(Ang1, Ang2) As Integer
    UX = Sin(WorksheetFunction.Radians(Ang1))
    UY = Cos(WorksheetFunction.Radians(Ang1))
    VX = Sin(WorksheetFunction.Radians(Ang2))
    VY = Cos(WorksheetFunction.Radians(Ang2))
    LeftRightByAzimuth = -Sgn(UX * VY - UY * VX)
End Function

Public Function App_Path() As String
   'Works like app.path in VB
   Dim str As String
   str = ThisDrawing.Application.VBE.ActiveVBProject.FileName
   App_Path = GetPathFromFilename(str)
End Function

Public Function GetPathFromFilename(sfile) As String
   Dim arr() As String
   arr = Split(sfile, "\", -1, vbTextCompare)
   GetPathFromFilename = Left(sfile, Len(sfile) - Len(arr(UBound(arr))))
End Function

Public Function Distance(Point1 As Variant, Point2 As Variant) As Double

  'Returns the distance between two points

  Dim dblDist As Double

  Dim dblXSl As Double

  Dim dblYSl As Double

  Dim dblZSl As Double

  Dim varErr As Variant

  On Error GoTo Err_Control

  'Calc distance

  dblXSl = (Point1(0) - Point2(0)) ^ 2

  dblYSl = (Point1(1) - Point2(1)) ^ 2

  dblZSl = (Point1(2) - Point2(2)) ^ 2

  dblDist = Sqr(dblXSl + dblYSl + dblZSl)

  'Return Distance

  Distance = dblDist

Exit_Here:

  Exit Function

Err_Control:

  Select Case Err.Number

  'Add additional Case selections here

    Case Else

    MsgBox Err.Description

    Err.Clear

    Resume Exit_Here

  End Select

End Function
