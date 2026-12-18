VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CGraphAxis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_HelpID = 2220
Attribute VB_Description = "PDSIGraphing.CGraphAxis"
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

' # #MODULE_SUMMARY Describes the Axis.

Private mvarMin As Double
Private mvarMax As Double
Private mvarUnit As Double
Private mvarReverse As Boolean
Private mvarDecimals As Integer
Private mvarLogScale As Boolean
Private mvarMinorUnit As Double
Private mvarShowMinorGridlines As Boolean
Private mvarShowGridlines As Boolean
Private mvarFont As CFont
Private mvarAxisColor As Long
Private mvarMinorAxisColor As Long
Private mvarAxisLineStyle As DrawStyleConstants
Private mvarMinorAxisLineStyle As DrawStyleConstants
Private mvarAxisTickMark As TickMarkConstants
Private mvarMinorAxisTickMark As TickMarkConstants
Private mvarShowScale As Boolean

' ##SUMMARY The font object.
' ##RETURNS A %CFont Class:PDSIGraphing~CFont% instance that represents the Axis font.
' ##EXAMPLEINTRO The following example sets the axis font settings.
' ##EXAMPLECODE Title="Example", Description="", Type="Source", _
          Source="'·set·the·axis·font<crlf> _
          myAxis.Font.FontName·=·&quot;Arial&quot;<crlf> _
          myAxis.Font.Size·=·10<crlf> _
          myAxis.Font.Bold·=·True<crlf><crlf>", Language="VB", InLine="True"
Public Property Get Font() As CFont
Attribute Font.VB_Description = "The font object."
Attribute Font.VB_HelpID = 2222
    Set Font = mvarFont
End Property
Public Property Set Font(ByVal vData As CFont)
    Set mvarFont = vData
End Property

' ##SUMMARY The MinorUnit property.
' ##RETURNS A Double indicating the Minor Unit interval for tick marks and gridlines
Public Property Get MinorUnit() As Double
Attribute MinorUnit.VB_Description = "A Double indicating the Minor Unit interval for tick marks and gridlines  "
Attribute MinorUnit.VB_HelpID = 2224
    MinorUnit = mvarMinorUnit
End Property
Public Property Let MinorUnit(ByVal vData As Double)
    mvarMinorUnit = vData
End Property

' ##SUMMARY The ShowGridLines property
' ##RETURNS A Boolean indicating the visibility of Major grid lines
Public Property Get ShowGridlines() As Boolean
Attribute ShowGridlines.VB_Description = "A Boolean indicating the visibility of Major grid lines  "
Attribute ShowGridlines.VB_HelpID = 2226
    ShowGridlines = mvarShowGridlines
End Property
Public Property Let ShowGridlines(ByVal vData As Boolean)
    mvarShowGridlines = vData
End Property


' ##SUMMARY The ShowMinorGridlines property
' ##RETURNS A Boolean indicating the visibility of Minor grid lines
Public Property Get ShowMinorGridlines() As Boolean
Attribute ShowMinorGridlines.VB_Description = "A Boolean indicating the visibility of Minor grid lines  "
Attribute ShowMinorGridlines.VB_HelpID = 2228
    ShowMinorGridlines = mvarShowMinorGridlines
End Property
Public Property Let ShowMinorGridlines(ByVal vData As Boolean)
    mvarShowMinorGridlines = vData
End Property


' ##SUMMARY The LogScale property
' ##RETURNS A Boolean indicating whether the Axis is using a Log Scale - used for Horner Plot only (scale .1 to 1)
Public Property Get LogScale() As Boolean
Attribute LogScale.VB_Description = "A Boolean indicating whether the Axis is using a Log Scale - used for Horner Plot only (scale .1 to 1)  "
Attribute LogScale.VB_HelpID = 2230
    LogScale = mvarLogScale
End Property
Public Property Let LogScale(ByVal vData As Boolean)
    mvarLogScale = vData
End Property


' ##SUMMARY The Decimals property
' ##RETURNS An Integer indicating decimal places to show on the Axis labels
Public Property Get Decimals() As Integer
Attribute Decimals.VB_Description = "An Integer indicating decimal places to show on the Axis labels  "
Attribute Decimals.VB_HelpID = 2232
    Decimals = mvarDecimals
End Property
Public Property Let Decimals(ByVal vData As Integer)
    mvarDecimals = vData
End Property

' ##SUMMARY The Reverse property
' ##RETURNS A Boolean indicating the values to be in Reverse order
Public Property Get Reverse() As Boolean
Attribute Reverse.VB_Description = "A Boolean indicating the values to be in Reverse order  "
Attribute Reverse.VB_HelpID = 2234
    Reverse = mvarReverse
End Property
Public Property Let Reverse(ByVal vData As Boolean)
    mvarReverse = vData
End Property


' ##SUMMARY The Unit property
' ##RETURNS A Double indicating the Major Unit interval for tick marks and gridlines
Public Property Get Unit() As Double
Attribute Unit.VB_Description = "A Double indicating the Major Unit interval for tick marks and gridlines  "
Attribute Unit.VB_HelpID = 2236
    Unit = mvarUnit
End Property
Public Property Let Unit(ByVal vData As Double)
    mvarUnit = vData
End Property

' ##SUMMARY The Max property
' ##RETURNS A Double indicating the Maximum value for the Axis
Public Property Get Max() As Double
Attribute Max.VB_Description = "A Double indicating the Maximum value for the Axis  "
Attribute Max.VB_HelpID = 2238
    Max = mvarMax
End Property
Public Property Let Max(ByVal vData As Double)
    mvarMax = vData
End Property

' ##SUMMARY The Min property
' ##RETURNS A Double indicating the Minimum value for the Axis
Public Property Get Min() As Double
Attribute Min.VB_Description = "A Double indicating the Minimum value for the Axis  "
Attribute Min.VB_HelpID = 2240
    Min = mvarMin
End Property
Public Property Let Min(ByVal vData As Double)
    mvarMin = vData
End Property


' ##SUMMARY The AxisColor property
' ##RETURNS A Long indicating the color for the Major Axis
Public Property Get AxisColor() As Long
Attribute AxisColor.VB_Description = "A Long indicating the color for the Major Axis  "
Attribute AxisColor.VB_HelpID = 2242
    AxisColor = mvarAxisColor
End Property
Public Property Let AxisColor(ByVal vData As Long)
    mvarAxisColor = vData
End Property


' ##SUMMARY The MinorAxisColor property
' ##RETURNS A Long indicating the color for the Minor Axis
Public Property Get MinorAxisColor() As Long
Attribute MinorAxisColor.VB_Description = "A Long indicating the color for the Minor Axis  "
Attribute MinorAxisColor.VB_HelpID = 2244
    MinorAxisColor = mvarMinorAxisColor
End Property
Public Property Let MinorAxisColor(ByVal vData As Long)
    mvarMinorAxisColor = vData
End Property


' ##SUMMARY The AxisLineStyle property
' ##RETURNS A %DrawStyle:PDSIGraphing~CDefinitions~DrawStyleConstants_EN% that represents _
          the line style for the Major Axis grid lines.
Public Property Get AxisLineStyle() As DrawStyleConstants
Attribute AxisLineStyle.VB_Description = "The AxisLineStyle property  "
Attribute AxisLineStyle.VB_HelpID = 2246
    AxisLineStyle = mvarAxisLineStyle
End Property
Public Property Let AxisLineStyle(ByVal vData As DrawStyleConstants)
    mvarAxisLineStyle = vData
End Property


' ##SUMMARY The MinorAxisLineStyle property
' ##RETURNS A %DrawStyle:PDSIGraphing~CDefinitions~DrawStyleConstants_EN% that represents _
          the line style for the Minor Axis grid lines.
Public Property Get MinorAxisLineStyle() As DrawStyleConstants
Attribute MinorAxisLineStyle.VB_Description = "The MinorAxisLineStyle property  "
Attribute MinorAxisLineStyle.VB_HelpID = 2248
    MinorAxisLineStyle = mvarMinorAxisLineStyle
End Property
Public Property Let MinorAxisLineStyle(ByVal vData As DrawStyleConstants)
    mvarMinorAxisLineStyle = vData
End Property


' ##SUMMARY The AxisTickMark property
' ##RETURNS A %TickMark:PDSIGraphing~CDefinitions~TickMarkConstants_EN% that represents _
          the tick mark style for the Major Axis grid lines.
Public Property Get AxisTickMark() As TickMarkConstants
Attribute AxisTickMark.VB_Description = "The AxisTickMark property  "
Attribute AxisTickMark.VB_HelpID = 2250
    AxisTickMark = mvarAxisTickMark
End Property
Public Property Let AxisTickMark(ByVal vData As TickMarkConstants)
    mvarAxisTickMark = vData
End Property


' ##SUMMARY The MinorAxisTickMark property
' ##RETURNS A %TickMark:PDSIGraphing~CDefinitions~TickMarkConstants_EN% that represents _
          the tick mark style for the Minor Axis grid lines.
Public Property Get MinorAxisTickMark() As TickMarkConstants
Attribute MinorAxisTickMark.VB_Description = "The MinorAxisTickMark property  "
Attribute MinorAxisTickMark.VB_HelpID = 2252
    MinorAxisTickMark = mvarMinorAxisTickMark
End Property
Public Property Let MinorAxisTickMark(ByVal vData As TickMarkConstants)
    mvarMinorAxisTickMark = vData
End Property


' ##SUMMARY The ShowScale property
' ##RETURNS A Boolean that indicates whether the scale should be displayed.
Public Property Get ShowScale() As Boolean
Attribute ShowScale.VB_Description = "The ShowScale property  "
Attribute ShowScale.VB_HelpID = 2254
    ShowScale = mvarShowScale
End Property
Public Property Let ShowScale(ByVal vData As Boolean)
    mvarShowScale = vData
End Property

' # # CGraphAxis.Initialise
' # #   Min -> 0
' # #   Max -> 100
' # #   Decimals -> 0
' # #   LogScale -> False
' # #   MinorUnit -> 0
' # #   Reverse -> False
' # #   Unit -> 10
   
' # #   AxisColor -> vbBlack
' # #   MinorAxisColor -> vbBlack
   
' # #   ShowGridlines -> True
' # #   ShowMinorGridlines -> False
' # #   ShowScale -> True
   
' # #   AxisLineStyle -> vbSolid
' # #   MinorAxisLineStyle -> vbDot
   
' # #   AxisTickMark -> tmNone
' # #   MinorAxisTickMark -> tmNone
Private Sub Class_Initialize()
   mvarMin = 0
   mvarMax = 100
   mvarDecimals = 0
   mvarLogScale = False
   mvarMinorUnit = 0
   mvarReverse = False
   mvarUnit = 10
   
   mvarAxisColor = vbBlack
   mvarMinorAxisColor = vbBlack
   
   mvarShowGridlines = True
   mvarShowMinorGridlines = False
   mvarShowScale = True
   
   mvarAxisLineStyle = vbSolid
   mvarMinorAxisLineStyle = vbDot
   
   mvarAxisTickMark = tmNone
   mvarMinorAxisTickMark = tmNone
   
   Set mvarFont = New CFont
End Sub

Private Sub Class_Terminate()
   If Not (mvarFont Is Nothing) Then
      Set mvarFont = Nothing
   End If
End Sub
