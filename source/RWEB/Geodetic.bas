Attribute VB_Name = "Geodetic"
Option Explicit

Dim L4 As Double        'Latitude in radians
Dim D1 As Double        'Latitude in decimal degrees
Dim L5 As Double        'Longitude in radians
Dim D2 As Double        'Longitude in decimal degrees
Dim SMA As Double       'semimajor axis a
Dim ESQR As Double      'eccentricity squared
Dim ZPI As Double
Dim O As Integer, O1 As Integer

Dim u As Double
Dim L2 As Double
Dim L3 As Double
Dim A5 As Double
Dim B5 As Double
Dim C5 As Double
Dim D5 As Double
Dim E5 As Double
Dim F5 As Double
Dim M1 As Double
Dim L8 As Double
Dim L9 As Double
Dim N9 As Double
Dim L7I As Double
Dim L6 As Double
Dim L7 As Double
Dim L As Double
Dim FMT As Integer
Dim IOUT As Integer
Dim p As Integer
Dim SCALFAC As Single       'Scaling factor
Dim EASTF As Double         'False Easting
Dim NORTHF As Double        'False Northing
Dim i As Integer
Dim LAMBDA0 As Double
Dim Z7 As Double
Dim Z8 As Double
Dim V0 As Double
Dim N0 As Double
Dim T0 As Double
Dim EAST  As Double
Dim NORTH As Double



Public Sub DMS2Rad(deg As Integer, min As Integer, sec As Double, _
  degdec As Double, Rads As Double)


' ********************************************
' converts Degrees Minutes Seconds To Radians
' ********************************************
 
  Dim z As Double
  Dim Z1 As Double
  Dim Z2 As Double
  Dim Z3 As Double
  Dim ZPI As Double
  
  ZPI = 3.14159265358989

  z = sec
  Z1 = min
  Z2 = Abs(deg)
  Z3 = (((z / 60) + Z1) / 60) + Z2  ' Z3 IS DECIMAL DEGREEES
  If deg < 0 Then Z3 = -Z3
  

  Rads = Z3 / (180# / ZPI)
  degdec = Z3

End Sub


Public Sub geo2utm(lat_deg As Integer, lat_min As Integer, lat_sec As Double, _
  long_deg As Integer, long_min As Integer, long_sec As Double, _
  Easting As Double, Northing As Double, zone As Integer, majorsemi_axis As Double, _
  minorsemi_axis As Double, conversion_type As Integer, Optional bSuppressError As Boolean = False)
  
  
' conversion_type:-    1 = geo to utm
'                      2 = utm to geo

  

  On Error GoTo err_handler

  ZPI = 3.14159265358989
  SCALFAC = 0.9996
  EASTF = 500000#

  
' calculate eccentricity from semiminor axis
  SMA = majorsemi_axis
  ESQR = (majorsemi_axis ^ 2 - minorsemi_axis ^ 2) / majorsemi_axis ^ 2
  
' adjustments for Airy spheroid:-
  If Abs(SMA - 6377563.396) < 1 Then
    ESQR = 0.00667054
    EASTF = 400000#
    SCALFAC = 0.9996012717
    NORTHF = 100000#
  End If



  If conversion_type = 2 Then GoTo ConvertToUTM


' convert lats and longs to radians
  DMS2Rad lat_deg, lat_min, lat_sec, D1, L4
  DMS2Rad long_deg, long_min, long_sec, D2, L5
  
  
' set false northing
  If D1 < 0 Then
    NORTHF = 10000000#
  Else
    NORTHF = 0#
  End If
  

  i = 0
 
 ' **** MERIDIAN ARC ROUTINE ****
  A5 = 1 - 2 * ESQR / 8 - 12 * ESQR ^ 2 / 256 - 60 * ESQR ^ 3 / 3072 - 75 * ESQR ^ 4 / 16384 - 441 * ESQR ^ 5 / 65536#
  B5 = 3 * ESQR / 8 + 24 * ESQR ^ 2 / 256 + 135 * ESQR ^ 3 / 3072 + 105 * ESQR ^ 4 / 2048 + 2205 * ESQR ^ 5 / 65536#
  C5 = 15 * ESQR ^ 2 / 256 + 135 * ESQR ^ 3 / 3072 + 525 * ESQR ^ 4 / 4096 + 1575 * ESQR ^ 5 / 16384
  D5 = 35 * ESQR ^ 3 / 3072 + 175 * ESQR ^ 4 / 2048 + 11025 * ESQR ^ 5 / 131072#
  E5 = 315 * ESQR ^ 4 / 16384 + 2205 * ESQR ^ 5 / 65536#
  F5 = 693 * ESQR ^ 5 / 131072#
  M1 = SCALFAC * SMA * (A5 * L4 - B5 * Sin(2 * L4) + C5 * Sin(4 * L4) - D5 * Sin(6 * L4) + E5 * Sin(8 * L4) - F5 * Sin(10 * L4))
  zone = Int((D2 + 0.5) / 6 + 31)

' check nonstandard zone
  CheckZone zone
  
  LAMBDA0 = zone * 6 - 183
  Z7 = (D2 - LAMBDA0) / (180 / ZPI) * Cos(L4)
  V0 = SCALFAC * SMA / Sqr(1 - ESQR * Sin(L4) ^ 2)
  N0 = ESQR * Cos(L4) ^ 2 / (1 - ESQR)
  T0 = Tan(L4) ^ 2
  EAST = ((((2 * T0 - 58) * T0 + 14) * N0 + (T0 - 18) * T0 + 5) * (Z7 ^ 2 / 20) + N0 - T0 + 1)
  EAST = (EAST * (Z7 ^ 2 / 6) + 1) * V0 * Z7 + EASTF
  NORTH = ((T0 - 58) * T0 + 61) * (Z7 ^ 2 / 30) + (9 + 4 * N0) * N0 - T0 + 5
  NORTH = (NORTH * (Z7 ^ 2 / 12) + 1) * V0 * (Z7 ^ 2 / 2) * Tan(L4) + M1 + NORTHF
  If Int(EAST + 0.01) = Int(EAST) + 1 Then EAST = EAST + 0.01
  If Int(NORTH + 0.01) = Int(NORTH) + 1 Then NORTH = NORTH + 0.01
  
  Easting = EAST
  Northing = NORTH
  
  GoTo exit_sub
  
  
ConvertToUTM:

  LAMBDA0 = (zone * 6) - 183
  Z8 = LAMBDA0 / (180 / ZPI)
  EAST = Easting
  NORTH = Northing
  If NORTH < 0 Then NORTH = -(NORTH + 10000000#)
  
4520   'label
  L4 = NORTH / ((SCALFAC * SMA) * (1 - ESQR))
  A5 = 1 - 2 * ESQR / 8 - 12 * ESQR ^ 2 / 256 - 60 * ESQR ^ 3 / 3072
  B5 = 3 * ESQR / 8 + 24 * ESQR ^ 2 / 256 + 135 * ESQR ^ 3 / 3072
  C5 = 15 * ESQR ^ 2 / 256 + 135 * ESQR ^ 3 / 3072
  D5 = 35 * ESQR ^ 3 / 3072
4570   'label
  M1 = SCALFAC * SMA * (A5 * L4 - B5 * Sin(2 * L4) + C5 * Sin(4 * L4) - D5 * Sin(6 * L4))
  V0 = (SCALFAC * SMA) / Sqr(1 - ESQR * Sin(L4) ^ 2)
  N0 = ESQR * (Cos(L4)) ^ 2 / (1 - ESQR)
  L5 = (1 / V0) * (NORTH - M1) * (1 + N0)
  If Abs(L5) < 10 ^ -10 Then GoTo 4640
  L4 = L4 + L5
  GoTo 4570
4640   'label
  T0 = Tan(L4) ^ 2
  L9 = L4
  u = (EAST - EASTF) / V0
  L4 = ((2 + T0) * 45 * T0 + 61) * (u ^ 2 / 30) + (4 * N0 - 1) * N0 + (3 * N0 - 1) * 3 * T0 - 5
  L4 = -((L4 * (u ^ 2 / 12) + 1) * (u ^ 2 / 2) * (1 + N0) * Tan(L9)) + L9
  L7I = (4 * T0 + 3) * 2 * N0 + (6 * T0 + 7) * 4 * T0 + 5
  L7 = ((((L7I) * (u ^ 2 / 20) - N0 - 2 * T0 - 1) * (u ^ 2 / 6) + 1) * u * (1 / Cos(L9))) + Z8
  L4 = L4 * (180 / ZPI)
  L7 = L7 * (180 / ZPI)
  D1 = L4
  D2 = L7
  L = L4
  CheckZone zone
  Dec2DMS L, lat_deg, lat_min, lat_sec
  
  L = L7
  Dec2DMS L, long_deg, long_min, long_sec
 



exit_sub:
  Exit Sub
  
  
err_handler:
   If Not bSuppressError Then
      LogError Err.Number, Err.Description, "Geodetic.Geo2Utm"
   End If
   Resume Next 'exit_sub
End Sub

Private Sub CheckZone(zone As Integer)
  ' ********************************************
  ' *    MGRS NONSTANDARD ZONES SUBROUTINE     *
  ' ********************************************
  ' NORTHERN NONSTANDARD ZONES
  If D1 > 56 And D1 < 64 And D2 > 3 And D2 < 12 Then zone = 32
  If D1 > 72 And D2 > 0 And D2 < 9 Then zone = 31
  If D1 > 72 And D2 > 9 And D2 < 21 Then zone = 33
  If D1 > 72 And D2 > 21 And D2 < 33 Then zone = 35
  If D1 > 72 And D2 > 33 And D2 < 42 Then zone = 37

End Sub

Private Sub Dec2DMS(ddeg As Double, deg As Integer, min As Integer, sec As Double)

Dim Coord$
Dim L3 As Double

  Coord$ = Str$(ddeg)
  If InStr(Coord$, ".9999999") <> 0 Then ddeg = CInt(ddeg)
  ' THIS IMPROVES THE QUALITY OF THE ROUND FUNCTION AND PREVENTS
  ' FALSE READINGS

  deg = Fix(ddeg)
  L3 = (ddeg - deg) * 60
  min = Fix(L3)
  sec = (L3 - min) * 60
  

  Exit Sub
  
  
End Sub

