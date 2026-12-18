VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CMud"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'local variable(s) to hold property value(s)
Private mvarKey As String
Private mvarMudID As String
Private mvarDepthMD As Single
Private mvarMudWeightIn As Single
Private mvarMudWeightOut As Single
Private mvarROP As Single
Private mvarTorque As Single
Private mvarWOB As Single
Private mvarTempIn As Single
Private mvarTempOut As Single
Private mvarDXC As Single
Private mvarRPM As Single
Private mvarSPP As Single
Private mvarFlowRate As Single
Private mvarRotatingHrs As Single
Private mvarDrillHrs As Single
Private mvarBitm As Single
Private mvarBitRevs As Single
Private mvarPVT As Single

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


Public Property Let DepthMD(ByVal vData As Single)
    mvarDepthMD = vData
End Property
Public Property Get DepthMD() As Single
    DepthMD = mvarDepthMD
End Property


Public Property Let MudWeightOut(ByVal vData As Single)
    mvarMudWeightOut = vData
End Property
Public Property Get MudWeightOut() As Single
    MudWeightOut = mvarMudWeightOut
End Property


Public Property Let MudWeightIn(ByVal vData As Single)
    mvarMudWeightIn = vData
End Property
Public Property Get MudWeightIn() As Single
    MudWeightIn = mvarMudWeightIn
End Property


Public Property Let MudID(ByVal vData As String)
    mvarMudID = vData
End Property
Public Property Get MudID() As String
    MudID = mvarMudID
End Property


Public Property Let ROP(ByVal vData As Single)
    mvarROP = vData
End Property
Public Property Get ROP() As Single
    ROP = mvarROP
End Property


Public Property Let Torque(ByVal vData As Single)
    mvarTorque = vData
End Property
Public Property Get Torque() As Single
    Torque = mvarTorque
End Property


Public Property Let WOB(ByVal vData As Single)
    mvarWOB = vData
End Property
Public Property Get WOB() As Single
    WOB = mvarWOB
End Property


Public Property Let TempIn(ByVal vData As Single)
    mvarTempIn = vData
End Property
Public Property Get TempIn() As Single
    TempIn = mvarTempIn
End Property


Public Property Let TempOut(ByVal vData As Single)
    mvarTempOut = vData
End Property
Public Property Get TempOut() As Single
    TempOut = mvarTempOut
End Property


Public Property Let DXC(ByVal vData As Single)
    mvarDXC = vData
End Property
Public Property Get DXC() As Single
    DXC = mvarDXC
End Property


Public Property Let RPM(ByVal vData As Single)
    mvarRPM = vData
End Property
Public Property Get RPM() As Single
    RPM = mvarRPM
End Property


Public Property Let SPP(ByVal vData As Single)
    mvarSPP = vData
End Property
Public Property Get SPP() As Single
    SPP = mvarSPP
End Property


Public Property Let FlowRate(ByVal vData As Single)
    mvarFlowRate = vData
End Property
Public Property Get FlowRate() As Single
    FlowRate = mvarFlowRate
End Property


Public Property Let RotatingHrs(ByVal vData As Single)
    mvarRotatingHrs = vData
End Property
Public Property Get RotatingHrs() As Single
    RotatingHrs = mvarRotatingHrs
End Property


Public Property Let DrillHrs(ByVal vData As Single)
    mvarDrillHrs = vData
End Property
Public Property Get DrillHrs() As Single
    DrillHrs = mvarDrillHrs
End Property


Public Property Let Bitm(ByVal vData As Single)
    mvarBitm = vData
End Property
Public Property Get Bitm() As Single
    Bitm = mvarBitm
End Property


Public Property Let BitRevs(ByVal vData As Single)
    mvarBitRevs = vData
End Property
Public Property Get BitRevs() As Single
    BitRevs = mvarBitRevs
End Property


Public Property Let PVT(ByVal vData As Single)
    mvarPVT = vData
End Property
Public Property Get PVT() As Single
    PVT = mvarPVT
End Property

