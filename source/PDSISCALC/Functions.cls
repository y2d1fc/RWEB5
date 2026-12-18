VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Functions"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

Public globals As cSurveyGlobals

Public Function SurveyCalculation(dMeasuredDepth As Double, dInclination As Double, dAzimuth As Double, PointAbove As cSurveyPoint, ReturnPoint As cSurveyPoint) As Long
Dim pi As Double, conv As Double, term As Double, DL As Double, RF As Double
Dim dMD As Double, dn As Double, de As Double, dv As Double, ddep As Double, dazm As Double, dvs As Double

On Error GoTo error_handler
If (dMeasuredDepth < PointAbove.MeasuredDepth) Then
    GoTo error_handler
End If
If (dMeasuredDepth = PointAbove.MeasuredDepth) Then
    ReturnPoint.MeasuredDepth = PointAbove.MeasuredDepth
    ReturnPoint.Inclination = PointAbove.Inclination
    ReturnPoint.Azimuth = PointAbove.Azimuth
    ReturnPoint.TrueVerticalDepth = PointAbove.TrueVerticalDepth
    ReturnPoint.VerticalSection = PointAbove.VerticalSection
    ReturnPoint.NorthSouth = PointAbove.NorthSouth
    ReturnPoint.EastWest = PointAbove.EastWest
    ReturnPoint.TurnRate = PointAbove.TurnRate
    ReturnPoint.BuildRate = PointAbove.BuildRate
    ReturnPoint.DogLegSeverity = PointAbove.DogLegSeverity
    ReturnPoint.Northing = PointAbove.Northing
    ReturnPoint.Easting = PointAbove.Easting
    Exit Function
End If

If (globals.SurveyMethod <> 0) Then  'Only MinimumCurvature Method is implemented
    GoTo error_handler
End If

pi = 4# * Atn(1#)   ' 3.1415926......
conv = pi / 180#    ' convert degree to radians

'Read input values
ReturnPoint.MeasuredDepth = dMeasuredDepth
ReturnPoint.Azimuth = dAzimuth
ReturnPoint.Inclination = dInclination

'Calculate Dog Leg Angle
dMD = ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth
term = Cos((ReturnPoint.Inclination - PointAbove.Inclination) * conv) - Sin((PointAbove.Inclination) * conv) * Sin((ReturnPoint.Inclination) * conv) * (1# - Cos((ReturnPoint.Azimuth - PointAbove.Azimuth) * conv))
If (Sqr(-term * term + 1#)) = 0 Then
     DL = 0#
     RF = 1#
Else
    DL = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#))
    If DL = 0# Then
        RF = 1#
    Else
        RF = 2# / (DL) * Tan(DL / 2#)
    End If
End If
DL = DL * 180# / pi 'convert to degree from radians

'Calculate dogleg severity
If (globals.DogLegUnit = 1 And globals.DogLegDistance = 100) Then  'unit in ft, deg/100ft
    ReturnPoint.DogLegSeverity = DL / dMD * globals.DogLegDistance
ElseIf (globals.DogLegUnit = 1 And globals.DogLegDistance = 30) Then  'unit in ft, deg/30m
    ReturnPoint.DogLegSeverity = DL / (dMD * 0.3048) * globals.DogLegDistance
ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 30) Then  'unit in m, deg/30m
    ReturnPoint.DogLegSeverity = DL / dMD * globals.DogLegDistance
ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 100) Then  'unit in m, deg/100ft
    ReturnPoint.DogLegSeverity = DL / (dMD / 0.3048) * globals.DogLegDistance
End If

'Calculate north departure
dn = dMD / 2# * (Sin((PointAbove.Inclination) * conv) * Cos((PointAbove.Azimuth) * conv) + Sin((ReturnPoint.Inclination) * conv) * Cos((ReturnPoint.Azimuth) * conv)) * RF
ReturnPoint.NorthSouth = PointAbove.NorthSouth + dn
If (globals.DogLegUnit = 0) Then  ' unit in m
    ReturnPoint.Northing = PointAbove.Northing + dn
ElseIf (globals.DogLegUnit = 1) Then  'unit in ft, convert to m
    ReturnPoint.Northing = PointAbove.Northing + dn * 0.3048
End If

'Calculate east departure
de = dMD / 2# * (Sin((PointAbove.Inclination) * conv) * Sin((PointAbove.Azimuth) * conv) + Sin((ReturnPoint.Inclination) * conv) * Sin((ReturnPoint.Azimuth) * conv)) * RF
ReturnPoint.EastWest = PointAbove.EastWest + de
If (globals.DogLegUnit = 0) Then  ' unit in m
    ReturnPoint.Easting = PointAbove.Easting + de
ElseIf (globals.DogLegUnit = 1) Then  'unit in ft, convert to m
    ReturnPoint.Easting = PointAbove.Easting + de * 0.3048
End If

'Calculate true vertical depth
dv = dMD / 2# * (Cos((PointAbove.Inclination) * conv) + Cos((ReturnPoint.Inclination) * conv)) * RF
ReturnPoint.TrueVerticalDepth = PointAbove.TrueVerticalDepth + dv

'Calculate vertical section
ddep = Sqr(dn * dn + de * de)
If dn = 0 Then
    dazm = 90#
Else
    dazm = Atn(Abs(de / dn)) * 180# / pi
End If
If dn > 0 And de < 0 Then
    dazm = 360# - dazm
ElseIf dn < 0 And de < 0 Then
    dazm = 180# + dazm
ElseIf dn < 0 And de > 0 Then
    dazm = 180# - dazm
Else
    dazm = dazm
End If


dvs = ddep * Cos(globals.VerticalSectionAzimuth * conv - dazm * conv)
ReturnPoint.VerticalSection = PointAbove.VerticalSection + dvs

'Calculate build and turn rate
If (globals.DogLegUnit = 1 And globals.DogLegDistance = 100) Then  'unit in ft, deg/100ft
    ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
    ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
ElseIf (globals.DogLegUnit = 1 And globals.DogLegDistance = 30) Then  'unit in ft, deg/30m
    ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * 0.3048) * globals.DogLegDistance
    ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * 0.3048) * globals.DogLegDistance
ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 30) Then  'unit in m, deg/30m
    ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
    ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 100) Then  'unit in m, deg/100ft
    ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) / 0.3048) * globals.DogLegDistance
    ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) / 0.3048) * globals.DogLegDistance
End If

SurveyCalculation = 0
Exit Function
error_handler:
SurveyCalculation = 1
End Function

Public Function Interpolate(depth As Double, depthtype As Integer, PointAbove As cSurveyPoint, PointBelow As cSurveyPoint, ReturnPoint As cSurveyPoint) As Long
Dim pi As Double, conv As Double, term As Double, DL As Double, RF As Double
Dim DL1 As Double, DL2 As Double, RF1 As Double, RF2 As Double
Dim dMD As Double, dTVD As Double, dn As Double, de As Double, dv As Double, ddep As Double, dazm As Double, dvs As Double
Dim delMD As Double, delMDA As Double, delMDB As Double, deltamd As Double, deltav As Double
Dim slope As Double, intercept As Double
Dim iteration As Integer

On Error GoTo error_handler
If depthtype = 0 Then   'Given the measureddepth
    If (depth < PointAbove.MeasuredDepth) Or (depth > PointBelow.MeasuredDepth) Then
        GoTo error_handler
    End If
    If (depth = PointAbove.MeasuredDepth) Then
        ReturnPoint.MeasuredDepth = PointAbove.MeasuredDepth
        ReturnPoint.Inclination = PointAbove.Inclination
        ReturnPoint.Azimuth = PointAbove.Azimuth
        ReturnPoint.TrueVerticalDepth = PointAbove.TrueVerticalDepth
        ReturnPoint.VerticalSection = PointAbove.VerticalSection
        ReturnPoint.NorthSouth = PointAbove.NorthSouth
        ReturnPoint.EastWest = PointAbove.EastWest
        ReturnPoint.TurnRate = PointAbove.TurnRate
        ReturnPoint.BuildRate = PointAbove.BuildRate
        ReturnPoint.DogLegSeverity = PointAbove.DogLegSeverity
        ReturnPoint.Northing = PointAbove.Northing
        ReturnPoint.Easting = PointAbove.Easting
        Exit Function
    ElseIf (depth = PointBelow.MeasuredDepth) Then
        ReturnPoint.MeasuredDepth = PointBelow.MeasuredDepth
        ReturnPoint.Inclination = PointBelow.Inclination
        ReturnPoint.Azimuth = PointBelow.Azimuth
        ReturnPoint.TrueVerticalDepth = PointBelow.TrueVerticalDepth
        ReturnPoint.VerticalSection = PointBelow.VerticalSection
        ReturnPoint.NorthSouth = PointBelow.NorthSouth
        ReturnPoint.EastWest = PointBelow.EastWest
        ReturnPoint.TurnRate = PointBelow.TurnRate
        ReturnPoint.BuildRate = PointBelow.BuildRate
        ReturnPoint.DogLegSeverity = PointBelow.DogLegSeverity
        ReturnPoint.Northing = PointBelow.Northing
        ReturnPoint.Easting = PointBelow.Easting
        Exit Function
    End If
    
ElseIf depthtype = 1 Then  'Given true vertical depth
    If (depth < PointAbove.TrueVerticalDepth) Or (depth > PointBelow.TrueVerticalDepth) Then
        GoTo error_handler
    End If
    If (depth = PointAbove.TrueVerticalDepth) Then
        ReturnPoint.MeasuredDepth = PointAbove.MeasuredDepth
        ReturnPoint.Inclination = PointAbove.Inclination
        ReturnPoint.Azimuth = PointAbove.Azimuth
        ReturnPoint.TrueVerticalDepth = PointAbove.TrueVerticalDepth
        ReturnPoint.VerticalSection = PointAbove.VerticalSection
        ReturnPoint.NorthSouth = PointAbove.NorthSouth
        ReturnPoint.EastWest = PointAbove.EastWest
        ReturnPoint.TurnRate = PointAbove.TurnRate
        ReturnPoint.BuildRate = PointAbove.BuildRate
        ReturnPoint.DogLegSeverity = PointAbove.DogLegSeverity
        ReturnPoint.Northing = PointAbove.Northing
        ReturnPoint.Easting = PointAbove.Easting
        Exit Function
    ElseIf (depth = PointBelow.TrueVerticalDepth) Then
        ReturnPoint.MeasuredDepth = PointBelow.MeasuredDepth
        ReturnPoint.Inclination = PointBelow.Inclination
        ReturnPoint.Azimuth = PointBelow.Azimuth
        ReturnPoint.TrueVerticalDepth = PointBelow.TrueVerticalDepth
        ReturnPoint.VerticalSection = PointBelow.VerticalSection
        ReturnPoint.NorthSouth = PointBelow.NorthSouth
        ReturnPoint.EastWest = PointBelow.EastWest
        ReturnPoint.TurnRate = PointBelow.TurnRate
        ReturnPoint.BuildRate = PointBelow.BuildRate
        ReturnPoint.DogLegSeverity = PointBelow.DogLegSeverity
        ReturnPoint.Northing = PointBelow.Northing
        ReturnPoint.Easting = PointBelow.Easting
        Exit Function
    End If
   
End If

If depthtype = 0 Then  'Given the measureddepth
    pi = 4# * Atn(1#)
    conv = pi / 180#
    dMD = PointBelow.MeasuredDepth - PointAbove.MeasuredDepth
    ReturnPoint.MeasuredDepth = depth
    
    'To make sure given data follow minimum curvature method, recalculate delta TVD between the two survey stations
    term = Cos((PointBelow.Inclination - PointAbove.Inclination) * conv) - Sin((PointAbove.Inclination) * conv) * Sin((PointBelow.Inclination) * conv) * (1# - Cos((PointBelow.Azimuth - PointAbove.Azimuth) * conv))
   
    If (Sqr(-term * term + 1#)) = 0 Then
         DL = 0#
         RF = 1
    Else
         DL = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#))
         RF = 2# / (DL) * Tan(DL / 2#)
    End If
    dTVD = dMD / 2# * (Cos(PointAbove.Inclination * conv) + Cos(PointBelow.Inclination * conv)) * RF
    
    'Calculate inclination, azimuth
    DL1 = (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) / dMD * DL
    DL2 = DL - DL1
    If DL1 = 0 Then
        RF1 = 1#
    Else
        RF1 = 2# / (DL1) * Tan(DL1 / 2#)
    End If
    If DL2 = 0 Then
        RF2 = 1#
    Else
        RF2 = 2# / (DL2) * Tan(DL2 / 2#)
    End If
    delMDA = ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth
    delMDB = PointBelow.MeasuredDepth - ReturnPoint.MeasuredDepth
    term = 2# * dTVD
    term = term - RF1 * delMDA * Cos(PointAbove.Inclination * conv)
    term = term - RF2 * delMDB * Cos(PointBelow.Inclination * conv)
    term = term / (RF1 * delMDA + RF2 * delMDB)

    If (Sqr(-term * term + 1#)) = 0 Then
         ReturnPoint.Inclination = 0#
    Else
         ReturnPoint.Inclination = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#)) * 180# / pi
    End If
        
    If (PointAbove.Inclination = 0) Or (ReturnPoint.Inclination = 0) Then
        ReturnPoint.Azimuth = PointBelow.Azimuth
    Else
        term = Cos(ReturnPoint.Inclination * conv - PointAbove.Inclination * conv) - Cos(DL1)
        term = term / (Sin(PointAbove.Inclination * conv) * Sin(ReturnPoint.Inclination * conv))
        term = 1 - term
        '----------------------------------------------------------------------------
        'Modified by Zhixi 12/02/2004 to tackle the error caused by machine precision
        If term > 1# Then
            term = 1#
        End If
        '----------------------------------------------------------------------------
        If (Sqr(-term * term + 1#)) = 0 Then
             ReturnPoint.Azimuth = PointAbove.Azimuth
        Else
             ReturnPoint.Azimuth = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#)) * 180# / pi
             If PointBelow.Azimuth >= PointAbove.Azimuth Then
                 ReturnPoint.Azimuth = PointAbove.Azimuth + ReturnPoint.Azimuth
             Else
                 ReturnPoint.Azimuth = PointAbove.Azimuth - ReturnPoint.Azimuth
             End If
             If ReturnPoint.Azimuth >= 360# Then
                 ReturnPoint.Azimuth = ReturnPoint.Azimuth - 360#
             End If
        End If
    End If
    
    'Calculate dogleg severity
    dMD = delMDA
    DL1 = DL1 * 180# / pi  'convert to degree from radians
    If (globals.DogLegUnit = 1 And globals.DogLegDistance = 100) Then  'unit in ft, deg/100ft
        ReturnPoint.DogLegSeverity = DL1 / dMD * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 1 And globals.DogLegDistance = 30) Then  'unit in ft, deg/30m
        ReturnPoint.DogLegSeverity = DL1 / (dMD * 0.3048) * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 30) Then  'unit in m, deg/30m
        ReturnPoint.DogLegSeverity = DL1 / dMD * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 100) Then  'unit in m, deg/100ft
        ReturnPoint.DogLegSeverity = DL1 / (dMD / 0.3048) * globals.DogLegDistance
    End If

    'Calculate north departure
    'Modified by Zhixi 13/02/04-----------
    DL1 = DL1 * conv
    If DL1 = 0 Then
        RF = 1
    Else
        RF = 2# / (DL1) * Tan(DL1 / 2#)
    End If
    '-------------------------------------

    dn = dMD / 2# * (Sin((PointAbove.Inclination) * conv) * Cos((PointAbove.Azimuth) * conv) + Sin((ReturnPoint.Inclination) * conv) * Cos((ReturnPoint.Azimuth) * conv)) * RF
    ReturnPoint.NorthSouth = PointAbove.NorthSouth + dn
    If (globals.DogLegUnit = 0) Then  ' unit in m
        ReturnPoint.Northing = PointAbove.Northing + dn
    ElseIf (globals.DogLegUnit = 1) Then  'unit in ft, convert to m
        ReturnPoint.Northing = PointAbove.Northing + dn * 0.3048
    End If

    'Calculate east departure
    de = dMD / 2# * (Sin((PointAbove.Inclination) * conv) * Sin((PointAbove.Azimuth) * conv) + Sin((ReturnPoint.Inclination) * conv) * Sin((ReturnPoint.Azimuth) * conv)) * RF
    ReturnPoint.EastWest = PointAbove.EastWest + de
    If (globals.DogLegUnit = 0) Then  ' unit in m
        ReturnPoint.Easting = PointAbove.Easting + de
    ElseIf (globals.DogLegUnit = 1) Then  'unit in ft, convert to m
        ReturnPoint.Easting = PointAbove.Easting + de * 0.3048
    End If

    'Calculate true vertical depth
    dv = dMD / 2# * (Cos((PointAbove.Inclination) * conv) + Cos((ReturnPoint.Inclination) * conv)) * RF
    ReturnPoint.TrueVerticalDepth = PointAbove.TrueVerticalDepth + dv
    
    'Calculate vertical section
    ddep = Sqr(dn * dn + de * de)
    If dn = 0 Then
        dazm = 90#
    Else
        dazm = Atn(Abs(de / dn)) * 180# / pi
    End If
    If dn > 0 And de < 0 Then
        dazm = 360# - dazm
    ElseIf dn < 0 And de < 0 Then
        dazm = 180# + dazm
    ElseIf dn < 0 And de > 0 Then
        dazm = 180# - dazm
    Else
        dazm = dazm
    End If

    dvs = ddep * Cos(globals.VerticalSectionAzimuth * conv - dazm * conv)
    ReturnPoint.VerticalSection = PointAbove.VerticalSection + dvs

    'Calculate build and turn rate
    If (globals.DogLegUnit = 1 And globals.DogLegDistance = 100) Then  'unit in ft, deg/100ft
        ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
        ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 1 And globals.DogLegDistance = 30) Then  'unit in ft, deg/30m
        ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * 0.3048) * globals.DogLegDistance
        ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * 0.3048) * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 30) Then  'unit in m, deg/30m
        ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
        ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 100) Then  'unit in m, deg/100ft
        ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) / 0.3048) * globals.DogLegDistance
        ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) / 0.3048) * globals.DogLegDistance
    End If

ElseIf depthtype = 1 Then   'Given true vertical depth
    pi = 4# * Atn(1#)
    conv = pi / 180#
    ReturnPoint.TrueVerticalDepth = depth
    deltav = ReturnPoint.TrueVerticalDepth - PointAbove.TrueVerticalDepth
    dMD = PointBelow.MeasuredDepth - PointAbove.MeasuredDepth
    
    'To make sure given data follow minimum curvature method, recalculate delta TVD between the two survey stations
    term = Cos((PointBelow.Inclination - PointAbove.Inclination) * conv) - Sin((PointAbove.Inclination) * conv) * Sin((PointBelow.Inclination) * conv) * (1# - Cos((PointBelow.Azimuth - PointAbove.Azimuth) * conv))
    If (Sqr(-term * term + 1#)) = 0 Then
         DL = 0#
         RF = 1
    Else
         DL = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#))
         RF = 2# / (DL) * Tan(DL / 2#)
    End If
    dTVD = dMD / 2# * (Cos(PointAbove.Inclination * conv) + Cos(PointBelow.Inclination * conv)) * RF
    
    'Calculate inclination, azimuth and measured depth
    iteration = 0
    delMDA = 0
    ' Modified by Zhixi 13/02/2004 from delMDB=dTVD in order to cover the whole interval between the two survey stations
    delMDB = dMD
    dv = 0
    delMD = 0
    
    Do
        If dv < deltav Then
            delMDA = delMD
            delMD = delMD + (delMDB - delMDA) / 2#
        Else
            delMDB = delMD
            delMD = delMD - (delMDB - delMDA) / 2#
        End If
        DL1 = delMD / dMD * DL
        DL2 = DL - DL1
        If DL1 = 0 Then
            RF1 = 1#
        Else
            RF1 = 2# / (DL1) * Tan(DL1 / 2#)
        End If
        If DL2 = 0 Then
            RF2 = 1#
        Else
            RF2 = 2# / (DL2) * Tan(DL2 / 2#)
        End If
        term = 2# * dTVD
        term = term - RF1 * delMD * Cos(PointAbove.Inclination * conv)
        term = term - RF2 * (dMD - delMD) * Cos(PointBelow.Inclination * conv)
        term = term / (RF1 * delMD + RF2 * (dMD - delMD))
        If (Sqr(-term * term + 1#)) = 0 Then
             ReturnPoint.Inclination = 0#
        Else
             ReturnPoint.Inclination = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#)) * 180# / pi
        End If
        
        If (PointAbove.Inclination = 0) Or (ReturnPoint.Inclination = 0) Then
            ReturnPoint.Azimuth = PointBelow.Azimuth
        Else
            term = Cos(ReturnPoint.Inclination * conv - PointAbove.Inclination * conv) - Cos(DL1)
            term = term / (Sin(PointAbove.Inclination * conv) * Sin(ReturnPoint.Inclination * conv))
            term = 1 - term
            '----------------------------------------------------------------------------
            'Modified by Zhixi 12/02/2004 to tackle the error caused by machine precision
            If term > 1# Then
                term = 1#
            End If
            '----------------------------------------------------------------------------
            If (-term * term + 1#) = 0 Then
                 ReturnPoint.Azimuth = PointAbove.Azimuth
            Else
                 ReturnPoint.Azimuth = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#)) * 180# / pi
                 If PointBelow.Azimuth >= PointAbove.Azimuth Then
                     ReturnPoint.Azimuth = PointAbove.Azimuth + ReturnPoint.Azimuth
                 Else
                     ReturnPoint.Azimuth = PointAbove.Azimuth - ReturnPoint.Azimuth
                 End If
                 If ReturnPoint.Azimuth >= 360# Then
                     ReturnPoint.Azimuth = ReturnPoint.Azimuth - 360#
                 End If
            End If
        End If
        dv = delMD / 2# * (Cos(PointAbove.Inclination * conv) + Cos(ReturnPoint.Inclination * conv)) * RF1
        iteration = iteration + 1
    Loop While (Abs(dv - deltav) > 0.00001) And iteration < 200000#
    ReturnPoint.MeasuredDepth = PointAbove.MeasuredDepth + delMD
    
    'Calculate dogleg severity
    dMD = delMD
    DL1 = DL1 * 180# / pi  'convert to degree from radians
    If (globals.DogLegUnit = 1 And globals.DogLegDistance = 100) Then  'unit in ft, deg/100ft
        ReturnPoint.DogLegSeverity = DL1 / dMD * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 1 And globals.DogLegDistance = 30) Then  'unit in ft, deg/30m
        ReturnPoint.DogLegSeverity = DL1 / (dMD * 0.3048) * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 30) Then  'unit in m, deg/30m
        ReturnPoint.DogLegSeverity = DL1 / dMD * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 100) Then  'unit in m, deg/100ft
        ReturnPoint.DogLegSeverity = DL1 / (dMD / 0.3048) * globals.DogLegDistance
    End If

    'Calculate north departure
    'Modified by Zhixi 13/02/04-----------
    DL1 = DL1 * conv
    If DL1 = 0 Then
        RF = 1
    Else
        RF = 2# / (DL1) * Tan(DL1 / 2#)
    End If
    '-------------------------------------
    dn = dMD / 2# * (Sin((PointAbove.Inclination) * conv) * Cos((PointAbove.Azimuth) * conv) + Sin((ReturnPoint.Inclination) * conv) * Cos((ReturnPoint.Azimuth) * conv)) * RF
    ReturnPoint.NorthSouth = PointAbove.NorthSouth + dn
    If (globals.DogLegUnit = 0) Then  ' unit in m
        ReturnPoint.Northing = PointAbove.Northing + dn
    ElseIf (globals.DogLegUnit = 1) Then  'unit in ft, convert to m
        ReturnPoint.Northing = PointAbove.Northing + dn * 0.3048
    End If

    'Calculate east departure
    de = dMD / 2# * (Sin((PointAbove.Inclination) * conv) * Sin((PointAbove.Azimuth) * conv) + Sin((ReturnPoint.Inclination) * conv) * Sin((ReturnPoint.Azimuth) * conv)) * RF
    ReturnPoint.EastWest = PointAbove.EastWest + de
    If (globals.DogLegUnit = 0) Then  ' unit in m
        ReturnPoint.Easting = PointAbove.Easting + de
    ElseIf (globals.DogLegUnit = 1) Then  'unit in ft, convert to m
        ReturnPoint.Easting = PointAbove.Easting + de * 0.3048
    End If
   
    'Calculate vertical section
    ddep = Sqr(dn * dn + de * de)
    If dn = 0 Then
        dazm = 90#
    Else
        dazm = Atn(Abs(de / dn)) * 180# / pi
    End If
    If dn > 0 And de < 0 Then
        dazm = 360# - dazm
    ElseIf dn < 0 And de < 0 Then
        dazm = 180# + dazm
    ElseIf dn < 0 And de > 0 Then
        dazm = 180# - dazm
    Else
        dazm = dazm
    End If

    dvs = ddep * Cos(globals.VerticalSectionAzimuth * conv - dazm * conv)
    ReturnPoint.VerticalSection = PointAbove.VerticalSection + dvs

    'Calculate build and turn rate
    If (globals.DogLegUnit = 1 And globals.DogLegDistance = 100) Then  'unit in ft, deg/100ft
        ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
        ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 1 And globals.DogLegDistance = 30) Then  'unit in ft, deg/30m
        ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * 0.3048) * globals.DogLegDistance
        ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * 0.3048) * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 30) Then  'unit in m, deg/30m
        ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
        ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / (ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) * globals.DogLegDistance
    ElseIf (globals.DogLegUnit = 0 And globals.DogLegDistance = 100) Then  'unit in m, deg/100ft
        ReturnPoint.BuildRate = (ReturnPoint.Inclination - PointAbove.Inclination) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) / 0.3048) * globals.DogLegDistance
        ReturnPoint.TurnRate = (ReturnPoint.Azimuth - PointAbove.Azimuth) / ((ReturnPoint.MeasuredDepth - PointAbove.MeasuredDepth) / 0.3048) * globals.DogLegDistance
    End If
  
End If

Interpolate = 0
Exit Function
error_handler:
Interpolate = 1

End Function

Public Function Extrapolate(depth As Double, calcmode As Integer, dInclination As Double, dDoglegAngle As Double, dNorthSouth As Double, dEastWest As Double, LastSurveyPoint As cSurveyPoint, ReturnPoint As cSurveyPoint) As Long

Dim pi As Double, conv As Double, term As Double, DL As Double, RF As Double, dTVD As Double
Dim dMD As Double, dn As Double, de As Double, dv As Double
Dim delMD As Double, delMDA As Double, delMDB As Double
Dim a As Double, b As Double
Dim iteration As Integer, iteration1 As Integer

On Error GoTo error_handler

If (calcmode = 0) Or (calcmode = 2) Or (calcmode = 4) Then        'Given measured depth
    If (depth < LastSurveyPoint.MeasuredDepth) Then
        GoTo error_handler
    End If
    If (depth = LastSurveyPoint.MeasuredDepth) Then
        ReturnPoint.MeasuredDepth = LastSurveyPoint.MeasuredDepth
        ReturnPoint.Inclination = LastSurveyPoint.Inclination
        ReturnPoint.Azimuth = LastSurveyPoint.Azimuth
        ReturnPoint.TrueVerticalDepth = LastSurveyPoint.TrueVerticalDepth
        ReturnPoint.VerticalSection = LastSurveyPoint.VerticalSection
        ReturnPoint.NorthSouth = LastSurveyPoint.NorthSouth
        ReturnPoint.EastWest = LastSurveyPoint.EastWest
        ReturnPoint.TurnRate = LastSurveyPoint.TurnRate
        ReturnPoint.BuildRate = LastSurveyPoint.BuildRate
        ReturnPoint.DogLegSeverity = LastSurveyPoint.DogLegSeverity
        ReturnPoint.Northing = LastSurveyPoint.Northing
        ReturnPoint.Easting = LastSurveyPoint.Easting
        Exit Function
    End If

ElseIf (calcmode = 1) Or (calcmode = 3) Or (calcmode = 5) Then   'Given true vertical depth
    If (depth < LastSurveyPoint.TrueVerticalDepth) Then
        GoTo error_handler
    End If
    If (depth = LastSurveyPoint.TrueVerticalDepth) Then
        ReturnPoint.MeasuredDepth = LastSurveyPoint.MeasuredDepth
        ReturnPoint.Inclination = LastSurveyPoint.Inclination
        ReturnPoint.Azimuth = LastSurveyPoint.Azimuth
        ReturnPoint.TrueVerticalDepth = LastSurveyPoint.TrueVerticalDepth
        ReturnPoint.VerticalSection = LastSurveyPoint.VerticalSection
        ReturnPoint.NorthSouth = LastSurveyPoint.NorthSouth
        ReturnPoint.EastWest = LastSurveyPoint.EastWest
        ReturnPoint.TurnRate = LastSurveyPoint.TurnRate
        ReturnPoint.BuildRate = LastSurveyPoint.BuildRate
        ReturnPoint.DogLegSeverity = LastSurveyPoint.DogLegSeverity
        ReturnPoint.Northing = LastSurveyPoint.Northing
        ReturnPoint.Easting = LastSurveyPoint.Easting
        Exit Function
    End If

End If

pi = 4# * Atn(1#)
conv = pi / 180#

If calcmode = 0 Then   'Given measured depth, (inclination?), last survey point using StraightLine
    ReturnPoint.MeasuredDepth = depth
    
    'Calculate inclination and azimuth
    If dInclination = 0 Then
        ReturnPoint.Inclination = LastSurveyPoint.Inclination  'Using StraightLine
    Else
        ReturnPoint.Inclination = dInclination  'given inclination
    End If
    ReturnPoint.Azimuth = LastSurveyPoint.Azimuth  'Using StraightLine
    If SurveyCalculation(ReturnPoint.MeasuredDepth, ReturnPoint.Inclination, ReturnPoint.Azimuth, LastSurveyPoint, ReturnPoint) = 0 Then
        Exit Function
    Else
        GoTo error_handler
    End If

ElseIf calcmode = 1 Then   'Given TVD, (inclination?), last survey point using StraightLine
    ReturnPoint.TrueVerticalDepth = depth
    
    'Calculate inclination and azimuth
    If dInclination = 0 Then
        ReturnPoint.Inclination = LastSurveyPoint.Inclination  'Using StraightLine
    Else
        ReturnPoint.Inclination = dInclination  'given inclination
    End If
    ReturnPoint.Azimuth = LastSurveyPoint.Azimuth  'Using StraightLine

    'Calculate measured depth
    term = Cos((ReturnPoint.Inclination - LastSurveyPoint.Inclination) * conv) - Sin((LastSurveyPoint.Inclination) * conv) * Sin((ReturnPoint.Inclination) * conv) * (1# - Cos((ReturnPoint.Azimuth - LastSurveyPoint.Azimuth) * conv))
    If (Sqr(-term * term + 1#)) = 0 Then
         DL = 0#
         RF = 1#
    Else
        DL = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#))
        If DL = 0# Then
            RF = 1#
        Else
            RF = 2# / (DL) * Tan(DL / 2#)
        End If
    End If
    dMD = 2# * (ReturnPoint.TrueVerticalDepth - LastSurveyPoint.TrueVerticalDepth)
    dMD = dMD / (Cos(LastSurveyPoint.Inclination * conv) + Cos(ReturnPoint.Inclination * conv))
    dMD = dMD / RF
    ReturnPoint.MeasuredDepth = LastSurveyPoint.MeasuredDepth + dMD
    If SurveyCalculation(ReturnPoint.MeasuredDepth, ReturnPoint.Inclination, ReturnPoint.Azimuth, LastSurveyPoint, ReturnPoint) = 0 Then
        ReturnPoint.TrueVerticalDepth = depth
        Exit Function
    Else
        GoTo error_handler
    End If

ElseIf calcmode = 2 Then   'Given measured depth, inclination, last survey point using Dogleg
    ReturnPoint.MeasuredDepth = depth
    
    'Calculate inclination and azimuth
    ReturnPoint.Inclination = dInclination  'given inclination
    DL = dDoglegAngle
    If (LastSurveyPoint.Inclination = 0) Or (ReturnPoint.Inclination = 0) Then
        ReturnPoint.Azimuth = LastSurveyPoint.Azimuth
    Else
        term = Cos(ReturnPoint.Inclination * conv - LastSurveyPoint.Inclination * conv) - Cos(DL * conv)
        term = term / (Sin(LastSurveyPoint.Inclination * conv) * Sin(ReturnPoint.Inclination * conv))
        term = 1 - term
        
        '----------------------------------------------------------------------------
        'Modified by Zhixi 12/02/2004 to tackle the error caused by machine precision
        If term > 1# Then
            term = 1#
        End If
        '----------------------------------------------------------------------------
        
        If (Sqr(-term * term + 1#)) = 0 Then
             ReturnPoint.Azimuth = LastSurveyPoint.Azimuth
        Else
             ReturnPoint.Azimuth = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#)) * 180# / pi
             ReturnPoint.Azimuth = LastSurveyPoint.Azimuth + ReturnPoint.Azimuth 'Solution not unique!!!!!
             'possible that ReturnPoint.Azimuth = LastSurveyPoint.Azimuth - ReturnPoint.Azimuth 'Solution not unique!!!!!
        End If
        If ReturnPoint.Azimuth >= 360# Then
            ReturnPoint.Azimuth = ReturnPoint.Azimuth - 360#
        End If

    End If
    If SurveyCalculation(ReturnPoint.MeasuredDepth, ReturnPoint.Inclination, ReturnPoint.Azimuth, LastSurveyPoint, ReturnPoint) = 0 Then
        Exit Function
    Else
        GoTo error_handler
    End If

ElseIf calcmode = 3 Then   'Given TVD, inclination, last survey point using Dogleg
    ReturnPoint.TrueVerticalDepth = depth
     
    'Calculate inclination and azimuth
    ReturnPoint.Inclination = dInclination  'given inclination
    DL = dDoglegAngle
    If (LastSurveyPoint.Inclination = 0) Or (ReturnPoint.Inclination = 0) Then
        ReturnPoint.Azimuth = LastSurveyPoint.Azimuth
    Else
        term = Cos(ReturnPoint.Inclination * conv - LastSurveyPoint.Inclination * conv) - Cos(DL * conv)
        term = term / (Sin(LastSurveyPoint.Inclination * conv) * Sin(ReturnPoint.Inclination * conv))
        term = 1 - term
        '----------------------------------------------------------------------------
        'Modified by Zhixi 12/02/2004 to tackle the error caused by machine precision
        If term > 1# Then
            term = 1#
        End If
        '----------------------------------------------------------------------------
        
        If (Sqr(-term * term + 1#)) = 0 Then
             ReturnPoint.Azimuth = LastSurveyPoint.Azimuth
        Else
             ReturnPoint.Azimuth = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#)) * 180# / pi
             ReturnPoint.Azimuth = LastSurveyPoint.Azimuth + ReturnPoint.Azimuth 'Solution not unique!!!!!
             'possible that ReturnPoint.Azimuth = LastSurveyPoint.Azimuth - ReturnPoint.Azimuth 'Solution not unique!!!!!
        End If
        If ReturnPoint.Azimuth >= 360# Then
            ReturnPoint.Azimuth = ReturnPoint.Azimuth - 360#
        End If
    End If

    'Calculate measured depth
    term = Cos((ReturnPoint.Inclination - LastSurveyPoint.Inclination) * conv) - Sin((LastSurveyPoint.Inclination) * conv) * Sin((ReturnPoint.Inclination) * conv) * (1# - Cos((ReturnPoint.Azimuth - LastSurveyPoint.Azimuth) * conv))
    If (Sqr(-term * term + 1#)) = 0 Then
         DL = 0#
         RF = 1#
    Else
        DL = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#))
        If DL = 0# Then
            RF = 1#
        Else
            RF = 2# / (DL) * Tan(DL / 2#)
        End If
    End If
    dMD = 2# * (ReturnPoint.TrueVerticalDepth - LastSurveyPoint.TrueVerticalDepth)
    dMD = dMD / (Cos(LastSurveyPoint.Inclination * conv) + Cos(ReturnPoint.Inclination * conv))
    dMD = dMD / RF
    ReturnPoint.MeasuredDepth = LastSurveyPoint.MeasuredDepth + dMD
    If SurveyCalculation(ReturnPoint.MeasuredDepth, ReturnPoint.Inclination, ReturnPoint.Azimuth, LastSurveyPoint, ReturnPoint) = 0 Then
        ReturnPoint.TrueVerticalDepth = depth
        Exit Function
    Else
        GoTo error_handler
    End If
    
ElseIf calcmode = 4 Then   'Given measured depth, last survey point using NS, EW
    ReturnPoint.MeasuredDepth = depth
    ReturnPoint.NorthSouth = dNorthSouth
    ReturnPoint.EastWest = dEastWest
    
    'Calculate inclination and azimuth
    dn = ReturnPoint.NorthSouth - LastSurveyPoint.NorthSouth
    de = ReturnPoint.EastWest - LastSurveyPoint.EastWest
    dMD = ReturnPoint.MeasuredDepth - LastSurveyPoint.MeasuredDepth
    a = Sin(LastSurveyPoint.Inclination * conv) * Cos(LastSurveyPoint.Azimuth * conv)
    b = Sin(LastSurveyPoint.Inclination * conv) * Sin(LastSurveyPoint.Azimuth * conv)
    iteration = 0
    DL = pi / 2#
    DLg = DL - 0.0001
    Do
        DL = DLg
        If DL = 0 Then
            RF = 1#
        Else
            RF = 2# / (DL) * Tan(DL / 2#)
        End If
        term = 2# * de / dMD / RF - b
        term = term / (2# * dn / dMD / RF - a)
        ReturnPoint.Azimuth = Atn(term) * 180# / pi
        If (LastSurveyPoint.Azimuth - ReturnPoint.Azimuth) > 90# Then
            ReturnPoint.Azimuth = ReturnPoint.Azimuth + 180#
        End If
        If (ReturnPoint.Azimuth - LastSurveyPoint.Azimuth) > 90# Then
            ReturnPoint.Azimuth = ReturnPoint.Azimuth + 180#
        End If
        If ReturnPoint.Azimuth >= 360# Then
            ReturnPoint.Azimuth = ReturnPoint.Azimuth - 360#
        End If
        If ReturnPoint.Azimuth < 0# Then
            ReturnPoint.Azimuth = ReturnPoint.Azimuth + 360#
        End If
       
        term = (2# * dn / dMD / RF - a) / Cos(ReturnPoint.Azimuth * conv)
        If (Sqr(-term * term + 1#)) = 0 Then
            ReturnPoint.Inclination = 90#
        Else
            ReturnPoint.Inclination = Atn(term / Sqr(-term * term + 1#)) * 180# / pi
        End If
        term = Cos((ReturnPoint.Inclination - LastSurveyPoint.Inclination) * conv) - Sin((LastSurveyPoint.Inclination) * conv) * Sin((ReturnPoint.Inclination) * conv) * (1# - Cos((ReturnPoint.Azimuth - LastSurveyPoint.Azimuth) * conv))
        If (Sqr(-term * term + 1#)) = 0 Then
            DLg = 0#
        Else
            DLg = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#))
        End If
        iteration = iteration + 1
    Loop While Abs(DL - DLg) > 0.000001 And iteration < 200000
    If ReturnPoint.Azimuth < 0 Then
        ReturnPoint.Azimuth = 360# - ReturnPoint.Azimuth
    End If
    If ReturnPoint.Azimuth < 0 Then
        ReturnPoint.Azimuth = 360# - ReturnPoint.Azimuth
    End If
    
    
    If SurveyCalculation(ReturnPoint.MeasuredDepth, ReturnPoint.Inclination, ReturnPoint.Azimuth, LastSurveyPoint, ReturnPoint) = 0 Then
        ReturnPoint.MeasuredDepth = depth
        ReturnPoint.NorthSouth = dNorthSouth
        ReturnPoint.EastWest = dEastWest
        Exit Function
    Else
        GoTo error_handler
    End If
    
ElseIf calcmode = 5 Then   'Given TVD depth, last survey point using NS, EW
    ReturnPoint.TrueVerticalDepth = depth
    ReturnPoint.NorthSouth = dNorthSouth
    ReturnPoint.EastWest = dEastWest
    
    'Calculate inclination, azimuth and measured depth
    dn = ReturnPoint.NorthSouth - LastSurveyPoint.NorthSouth
    de = ReturnPoint.EastWest - LastSurveyPoint.EastWest
    dv = ReturnPoint.TrueVerticalDepth - LastSurveyPoint.TrueVerticalDepth
    a = Sin(LastSurveyPoint.Inclination * conv) * Cos(LastSurveyPoint.Azimuth * conv)
    b = Sin(LastSurveyPoint.Inclination * conv) * Sin(LastSurveyPoint.Azimuth * conv)
    iteration1 = 0
    DL = pi / 2#
    DLg = DL - 0.0001
    
    delMDA = Sqr(dn * dn + de * de)
    delMDB = 2# * (2# * dv) / (2# * Cos(LastSurveyPoint.Inclination * conv))

    dTVD = 0
    dMD = delMDA
            
    Do
        If dv > dTVD Then
            delMDA = dMD
            dMD = dMD + (delMDB - delMDA) / 2#
        Else
            delMDB = dMD
            dMD = dMD - (delMDB - delMDA) / 2#
        End If
        iteration = 0
        DL = pi / 2#
        DLg = DL - 0.0001
        Do
            DL = DLg
            If DL = 0 Then
                RF = 1#
            Else
                RF = 2# / (DL) * Tan(DL / 2#)
            End If
            term = 2# * de / dMD / RF - b
            term = term / (2# * dn / dMD / RF - a)
            ReturnPoint.Azimuth = Atn(term) * 180# / pi
            If (LastSurveyPoint.Azimuth - ReturnPoint.Azimuth) > 90# Then
                ReturnPoint.Azimuth = ReturnPoint.Azimuth + 180#
            End If
            If (ReturnPoint.Azimuth - LastSurveyPoint.Azimuth) > 90# Then
                ReturnPoint.Azimuth = ReturnPoint.Azimuth + 180#
            End If
            If ReturnPoint.Azimuth >= 360# Then
                ReturnPoint.Azimuth = ReturnPoint.Azimuth - 360#
            End If
            If ReturnPoint.Azimuth < 0# Then
                ReturnPoint.Azimuth = ReturnPoint.Azimuth + 360#
            End If

            term = (2# * dn / dMD / RF - a) / Cos(ReturnPoint.Azimuth * conv)
            If (Sqr(-term * term + 1#)) = 0 Then
                ReturnPoint.Inclination = 90#
            Else
                ReturnPoint.Inclination = Atn(term / Sqr(-term * term + 1#)) * 180# / pi
            End If
            term = Cos((ReturnPoint.Inclination - LastSurveyPoint.Inclination) * conv) - Sin((LastSurveyPoint.Inclination) * conv) * Sin((ReturnPoint.Inclination) * conv) * (1# - Cos((ReturnPoint.Azimuth - LastSurveyPoint.Azimuth) * conv))
            If (Sqr(-term * term + 1#)) = 0 Then
                DLg = 0#
            Else
                DLg = (Atn((-term / Sqr(-term * term + 1#))) + 2# * Atn(1#))
            End If
            iteration = iteration + 1
        Loop While Abs(DL - DLg) > 0.000001 And iteration < 200000
        dTVD = dMD / 2# * (Cos(LastSurveyPoint.Inclination * conv) + Cos(ReturnPoint.Inclination * conv)) * RF
        iteration1 = iteration1 + 1
    Loop While Abs(dTVD - dv) > 0.00001 And iteration1 < 200000
    ReturnPoint.MeasuredDepth = LastSurveyPoint.MeasuredDepth + dMD
    
    If SurveyCalculation(ReturnPoint.MeasuredDepth, ReturnPoint.Inclination, ReturnPoint.Azimuth, LastSurveyPoint, ReturnPoint) = 0 Then
        ReturnPoint.TrueVerticalDepth = depth
        ReturnPoint.NorthSouth = dNorthSouth
        ReturnPoint.EastWest = dEastWest
        Exit Function
    Else
        GoTo error_handler
    End If
  
End If
Extrapolate = 0
Exit Function
error_handler:
Extrapolate = 1

End Function

