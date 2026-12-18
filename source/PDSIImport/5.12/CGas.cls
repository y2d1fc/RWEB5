VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CGas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarGasID As String
Private mvarGasTopDepth As Single
Private mvarGasBottomDepth As Single
Private mvarTotalGas As Single
Private mvarGasType As String
Private mvarLagDepthMD As Single

Private mvarC1 As Single
Private mvarC2 As Single
Private mvarC3 As Single
Private mvar_iC4 As Single
Private mvar_nC4 As Single
Private mvar_iC5 As Single
Private mvar_nC5 As Single

'ARS-20120625
Private mvar_CO2 As Single
Private mvar_H2S As Single
'end of ARS-20120625

Private mvarX As Single
Private mvarY As Single
Private mvarWidth As Single
Private mvarHeight As Single


Public Property Let X(ByVal vData As Single)
    mvarX = vData
End Property
Public Property Get X() As Single
    X = mvarX
End Property

Public Property Let Y(ByVal vData As Single)
    mvarY = vData
End Property
Public Property Get Y() As Single
    Y = mvarY
End Property

Public Property Let Width(ByVal vData As Single)
    mvarWidth = vData
End Property
Public Property Get Width() As Single
    Width = mvarWidth
End Property

Public Property Let Height(ByVal vData As Single)
    mvarHeight = vData
End Property
Public Property Get Height() As Single
    Height = mvarHeight
End Property


Public Property Let Key(ByVal vData As String)
    mvarKey = vData
End Property
Public Property Get Key() As String
    Key = mvarKey
End Property


Public Property Let GasTopDepth(ByVal vData As Single)
    mvarGasTopDepth = vData
End Property
Public Property Get GasTopDepth() As Single
    GasTopDepth = mvarGasTopDepth
End Property


Public Property Let GasBottomDepth(ByVal vData As Single)
    mvarGasBottomDepth = vData
End Property
Public Property Get GasBottomDepth() As Single
    GasBottomDepth = mvarGasBottomDepth
End Property


Public Property Let LagDepthMD(ByVal vData As Single)
    mvarLagDepthMD = vData
End Property
Public Property Get LagDepthMD() As Single
    LagDepthMD = mvarLagDepthMD
End Property


Public Property Let TotalGas(ByVal vData As Single)
    mvarTotalGas = vData
End Property
Public Property Get TotalGas() As Single
    TotalGas = mvarTotalGas
End Property


Public Property Let GasID(ByVal vData As String)
    mvarGasID = vData
End Property
Public Property Get GasID() As String
    GasID = mvarGasID
End Property


Public Property Let GasType(ByVal vData As String)
    mvarGasType = vData
End Property
Public Property Get GasType() As String
    GasType = mvarGasType
End Property


Public Property Let C1(ByVal vData As Single)
    mvarC1 = vData
End Property
Public Property Get C1() As Single
    C1 = mvarC1
End Property


Public Property Let C2(ByVal vData As Single)
    mvarC2 = vData
End Property
Public Property Get C2() As Single
    C2 = mvarC2
End Property


Public Property Let C3(ByVal vData As Single)
    mvarC3 = vData
End Property
Public Property Get C3() As Single
    C3 = mvarC3
End Property


Public Property Let iC4(ByVal vData As Single)
    mvar_iC4 = vData
End Property
Public Property Get iC4() As Single
    iC4 = mvar_iC4
End Property


Public Property Let nC4(ByVal vData As Single)
    mvar_nC4 = vData
End Property
Public Property Get nC4() As Single
    nC4 = mvar_nC4
End Property


Public Property Let iC5(ByVal vData As Single)
    mvar_iC5 = vData
End Property
Public Property Get iC5() As Single
    iC5 = mvar_iC5
End Property


Public Property Let nC5(ByVal vData As Single)
    mvar_nC5 = vData
End Property
Public Property Get nC5() As Single
    nC5 = mvar_nC5
End Property

'ARS-20120625
Public Property Let CO2(ByVal vData As Single)
    mvar_CO2 = vData
End Property
Public Property Get CO2() As Single
    CO2 = mvar_CO2
End Property

Public Property Let H2S(ByVal vData As Single)
    mvar_H2S = vData
End Property
Public Property Get H2S() As Single
    H2S = mvar_H2S
End Property
'end of ARS-20120625

