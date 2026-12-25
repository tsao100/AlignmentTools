' Egg curve = the piece [LS-LE, LS] of a full spiral whose end radius is the smaller radius:
'     g(t*) = Rmin / Rmax ,   LS = LE / (1 - t*)          (g = curvature ramp, kappa(s) = g(s/LS)/Rmin)
' SPIRAL   : g(t) = t                  ->  t* = Rmin/Rmax                (closed form)
' HALFSINE : g(t) = (1 - cos(pi t))/2  ->  t* = acos(1 - 2 Rmin/Rmax)/pi (closed form)
' The other spiral types have a curvature ramp that depends on R and LS; they are treated as SPIRAL.
Function EggType(Optional TT = "SPIRAL") As String
    If NormTransType(CStr(TT)) = "HALFSINE" Then EggType = "HALFSINE" Else EggType = "SPIRAL"
End Function

'Calculate the original spiral length of the egg curve (Original Length of Spiral)
Function OLS(R1, R2, LE, Optional TT = "SPIRAL")
    Dim ratio As Double, z As Double, ts As Double
    If EggType(TT) = "HALFSINE" Then
        If Abs(R1) >= Abs(R2) Then ratio = Abs(R2) / Abs(R1) Else ratio = Abs(R1) / Abs(R2)
        z = 1 - 2 * ratio
        ts = (2 * Atn(1) - Atn(z / Sqr(1 - z * z))) / (4 * Atn(1))      ' acos(z) / pi
        OLS = LE / (1 - ts)
    ElseIf Abs(R1) >= Abs(R2) Then
        OLS = LE * Abs(R1) / Abs(Abs(R1) - Abs(R2))
    Else
        OLS = LE * Abs(R2) / Abs(Abs(R1) - Abs(R2))
    End If
End Function

'Calculate the start X coordinate of the egg curve
'Both R1 and R2 must be signed
Function BEX(X1, Y1, R1, R2, LE, ALFA1, Optional TT = "SPIRAL")
    Dim et As String
    et = EggType(TT)
    LS = OLS(R1, R2, LE, et)
    If Abs(R1) >= Abs(R2) Then
        OALFA = ALFA1 - WorksheetFunction.Degrees(SpiralTheta(et, LS - LE, R2, LS))
        y = sy(0, 0, 0, LS - LE, R2, LS, 0, 90, et)
        x = sx(0, 0, 0, LS - LE, R2, LS, 0, 90, et)
        BEX = tx(X1, Y1, OALFA, 0, -x, y)
    Else
        OALFA = ALFA1 + WorksheetFunction.Degrees(SpiralTheta(et, LS, R1, LS))
        y = sy(0, 0, 0, LS, -R1, LS, 0, 90, et)
        x = sx(0, 0, 0, LS, -R1, LS, 0, 90, et)
        BEX = tx(X1, Y1, OALFA, 0, x, -y)
    End If
End Function

'Calculate the start Y coordinate of the egg curve
'Both R1 and R2 must be signed
Function BEY(X1, Y1, R1, R2, LE, ALFA1, Optional TT = "SPIRAL")
    Dim et As String
    et = EggType(TT)
    LS = OLS(R1, R2, LE, et)
    If Abs(R1) >= Abs(R2) Then
        OALFA = ALFA1 - WorksheetFunction.Degrees(SpiralTheta(et, LS - LE, R2, LS))
        y = sy(0, 0, 0, LS - LE, R2, LS, 0, 90, et)
        x = sx(0, 0, 0, LS - LE, R2, LS, 0, 90, et)
        BEY = ty(X1, Y1, OALFA, 0, -x, y)
    Else
        OALFA = ALFA1 + WorksheetFunction.Degrees(SpiralTheta(et, LS, R1, LS))
        y = sy(0, 0, 0, LS, -R1, LS, 0, 90, et)
        x = sx(0, 0, 0, LS, -R1, LS, 0, 90, et)
        BEY = ty(X1, Y1, OALFA, 0, x, -y)
    End If
End Function

'Calculate the start azimuth of the egg curve
'Both R1 and R2 must be signed
Function BEA(R1, R2, LE, ALFA1, Optional TT = "SPIRAL")
    Dim et As String
    et = EggType(TT)
    LS = OLS(R1, R2, LE, et)
    If Abs(R1) >= Abs(R2) Then
        BEA = ALFA1 - WorksheetFunction.Degrees(SpiralTheta(et, LS - LE, R2, LS))
    Else
        BEA = ALFA1 + WorksheetFunction.Degrees(SpiralTheta(et, LS, R1, LS)) + 180
    End If
End Function

'Calculate the X coordinate of the egg curve
'Both R1 and R2 must be signed
Function EX(X1, Y1, Asta, ALFA1, LE, R1, R2, Psta, w, TRANSITIONTYPE)
    Dim et As String
    et = EggType(TRANSITIONTYPE)
    XS = BEX(X1, Y1, R1, R2, LE, ALFA1, et)
    YS = BEY(X1, Y1, R1, R2, LE, ALFA1, et)
    LS = OLS(R1, R2, LE, et)
    Angle = BEA(R1, R2, LE, ALFA1, et)
    If Abs(R1) >= Abs(R2) Then
        R = R2
        Psta1 = Psta - Asta + LS - LE
        EX = sx(XS, YS, 0, Psta1, R, LS, w, Angle, et)
    Else
        R = -R1
        Psta1 = Asta + LS - Psta
        EX = sx(XS, YS, 0, Psta1, R, LS, -w, Angle, et)
    End If
End Function

'Calculate the Y coordinate of the egg curve
'Both R1 and R2 must be signed
Function EY(X1, Y1, Asta, ALFA1, LE, R1, R2, Psta, w, TRANSITIONTYPE)
    Dim et As String
    et = EggType(TRANSITIONTYPE)
    XS = BEX(X1, Y1, R1, R2, LE, ALFA1, et)
    YS = BEY(X1, Y1, R1, R2, LE, ALFA1, et)
    LS = OLS(R1, R2, LE, et)
    Angle = BEA(R1, R2, LE, ALFA1, et)
    If Abs(R1) >= Abs(R2) Then
        R = R2
        Psta1 = Psta - Asta + LS - LE
        EY = sy(XS, YS, 0, Psta1, R, LS, w, Angle, et)
    Else
        R = -R1
        Psta1 = Asta + LS - Psta
        EY = sy(XS, YS, 0, Psta1, R, LS, -w, Angle, et)
    End If
End Function

'Calculate the azimuth of the egg curve
'Both R1 and R2 must be signed
Function Ea(Asta, ALFA1, LE, R1, R2, Psta, Optional TT = "SPIRAL")
    Dim et As String, P1 As Double
    et = EggType(TT)
    LS = OLS(R1, R2, LE, et)
    Angle = BEA(R1, R2, LE, ALFA1, et)
    If Abs(R1) >= Abs(R2) Then
        R = R2
        P1 = Psta - Asta + LS - LE
        Ea = sa(0, P1, R, LS, Angle, et)
    Else
        R = -R1
        P1 = Asta + LS - Psta
        Ea = sa(0, P1, R, LS, Angle - 180, et)
    End If
End Function

'Calculate the radius of the egg curve
'Both R1 and R2 must be signed
Function Er(Asta, LE, R1, R2, Psta, Optional TT = "SPIRAL")
    Dim et As String, P1 As Double
    et = EggType(TT)
    LS = OLS(R1, R2, LE, et)
    If Abs(R1) >= Abs(R2) Then
        R = R2
        P1 = Psta - Asta + LS - LE
    Else
        R = -R1
        P1 = Asta + LS - Psta
    End If
    Er = Sgn(R) * SpiralRadius(et, P1, R, LS)
End Function

'Calculate the chainage of the egg curve
'Both R1 and R2 must be signed
Function EP(X1, Y1, Asta, ALFA1, LE, R1, R2, X2, Y2, Optional TT = "SPIRAL")
    Dim et As String
    et = EggType(TT)
    XS = BEX(X1, Y1, R1, R2, LE, ALFA1, et)
    YS = BEY(X1, Y1, R1, R2, LE, ALFA1, et)
    LS = OLS(R1, R2, LE, et)
    Angle = BEA(R1, R2, LE, ALFA1, et)
    If Abs(R1) >= Abs(R2) Then
        R = R2
        L = sp(0, R, LS, Angle, XS, YS, X2, Y2, et)
        EP = Asta + L - LS + LE
    Else
        R = -R1
        L = sp(0, R, LS, Angle, XS, YS, X2, Y2, et)
        EP = Asta + LS - L
    End If
End Function

'Calculate the offset of the egg curve
'Both R1 and R2 must be signed
Function EW(X1, Y1, Asta, ALFA1, LE, R1, R2, X2, Y2, Optional TT = "SPIRAL")
    Dim et As String
    et = EggType(TT)
    XS = BEX(X1, Y1, R1, R2, LE, ALFA1, et)
    YS = BEY(X1, Y1, R1, R2, LE, ALFA1, et)
    LS = OLS(R1, R2, LE, et)
    Angle = BEA(R1, R2, LE, ALFA1, et)
    If Abs(R1) >= Abs(R2) Then
        R = R2
        EW = sw(0, R, LS, Angle, XS, YS, X2, Y2, et)
    Else
        R = -R1
        EW = -sw(0, R, LS, Angle, XS, YS, X2, Y2, et)
    End If
End Function
