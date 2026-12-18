VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CGraphLabel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_HelpID = 2370
Attribute VB_Description = "Describes the GraphLabel."
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

' ##MODULE_SUMMARY Describes the GraphLabel.

Private mvarVisible As Boolean
Private mvarCaption As String
Private mvarTop As Double
Private mvarHeight As Double
Private mvarWide As Double
Private mvarLeftx As Double
Private mvarFont As CFont
Private mvarParent As Variant
Private mvarOffsetX As Double
Private mvarOffsetY As Double
Private mvarBackColor As Long
Private mvarBorderColor As Long

' ##SUMMARY The Font object
' ##RETURNS A %CFont Class:PDSIGraphing~CFont% instance that represents the GraphLabel font.
Public Property Get Font() As CFont
Attribute Font.VB_Description = "The Font object"
Attribute Font.VB_HelpID = 2372
    Set Font = mvarFont
End Property
Public Property Set Font(ByVal vData As CFont)
    Set mvarFont = vData
End Property

' ##SUMMARY The Parent object
' ##RETURNS The Parent object that the GraphLabel belongs to
' ##REMARKS This is only valid for GraphLabels attached to %CLine:PDSIGraphing~CLine% _
          objects
Public Property Get Parent() As Variant
Attribute Parent.VB_Description = "The Parent object  "
Attribute Parent.VB_HelpID = 2374
    Set Parent = mvarParent
End Property
Public Property Set Parent(ByVal vData As Variant)
    Set mvarParent = vData
End Property


' ##SUMMARY The Leftx property
' ##RETURNS A Double indicating the left position of the GraphLabel object
Public Property Get Leftx() As Double
Attribute Leftx.VB_Description = "A Double indicating the left position of the GraphLabel object  "
Attribute Leftx.VB_HelpID = 2376
    Leftx = mvarLeftx
End Property
Public Property Let Leftx(ByVal vData As Double)
    mvarLeftx = vData
End Property

' ##SUMMARY The Wide property
' ##RETURNS A Double indicating the width of the GraphLabel object
Public Property Get Wide() As Double
Attribute Wide.VB_Description = "A Double indicating the width of the GraphLabel object  "
Attribute Wide.VB_HelpID = 2378
    Wide = mvarWide
End Property
Public Property Let Wide(ByVal vData As Double)
    mvarWide = vData
End Property

' ##SUMMARY The Height property
' ##RETURNS A Double indicating the height of the GraphLabel object
Public Property Get Height() As Double
Attribute Height.VB_Description = "A Double indicating the height of the GraphLabel object  "
Attribute Height.VB_HelpID = 2380
    Height = mvarHeight
End Property
Public Property Let Height(ByVal vData As Double)
    mvarHeight = vData
End Property


' ##SUMMARY The Top property
' ##RETURNS A Double indicating the top position of the GraphLabel object
Public Property Get Top() As Double
Attribute Top.VB_Description = "A Double indicating the top position of the GraphLabel object  "
Attribute Top.VB_HelpID = 2382
    Top = mvarTop
End Property
Public Property Let Top(ByVal vData As Double)
    mvarTop = vData
End Property

' ##SUMMARY A OffsetX property
' ##RETURNS A Double indicating an offset from the left position of the GraphLabel object
' ##REMARKS The OffsetX is typically set when a GraphLabel object is moved object by a drag/drop operation
Public Property Get OffsetX() As Double
Attribute OffsetX.VB_Description = "A Double indicating an offset from the left position of the GraphLabel object  "
Attribute OffsetX.VB_HelpID = 2384
    OffsetX = mvarOffsetX
End Property
Public Property Let OffsetX(ByVal vData As Double)
    mvarOffsetX = vData
End Property


' ##SUMMARY A OffsetY property
' ##RETURNS A Double indicating an offset from the top position of the GraphLabel object
' ##REMARKS The OffsetY is typically set when a GraphLabel object is moved object by a drag/drop operation
Public Property Get OffsetY() As Double
Attribute OffsetY.VB_Description = "A Double indicating an offset from the top position of the GraphLabel object  "
Attribute OffsetY.VB_HelpID = 2386
    OffsetY = mvarOffsetY
End Property
Public Property Let OffsetY(ByVal vData As Double)
    mvarOffsetY = vData
End Property


' ##SUMMARY A BackColor property
' ##RETURNS A Long indicating the backgound color of the GraphLabel object
' ##REMARKS A value of -1 indicates transparency. This property not used for ChartLabel, XAxisLabel or YAxisLabel objects
Public Property Get BackColor() As Long
Attribute BackColor.VB_Description = "A Long indicating the backgound color of the GraphLabel object  "
Attribute BackColor.VB_HelpID = 2388
    BackColor = mvarBackColor
End Property
Public Property Let BackColor(ByVal vData As Long)
    mvarBackColor = vData
End Property


' ##SUMMARY A BorderColor property
' ##RETURNS A Long indicating the border color of the GraphLabel object
' ##REMARKS A value of -1 indicates no border. This property not used for ChartLabel, XAxisLabel or YAxisLabel objects
Public Property Get BorderColor() As Long
Attribute BorderColor.VB_Description = "A Long indicating the border color of the GraphLabel object  "
Attribute BorderColor.VB_HelpID = 2390
    BorderColor = mvarBorderColor
End Property
Public Property Let BorderColor(ByVal vData As Long)
    mvarBorderColor = vData
End Property


' ##SUMMARY A Caption property
' ##RETURNS A String indicating the text of the GraphLabel object
Public Property Get Caption() As String
Attribute Caption.VB_Description = "A String indicating the text of the GraphLabel object  "
Attribute Caption.VB_HelpID = 2392
    Caption = mvarCaption
End Property
Public Property Let Caption(ByVal vData As String)
    mvarCaption = vData
End Property


' ##SUMMARY A Visible property
' ##RETURNS A Boolean indicating whether or not the GraphLabel object is visible
Public Property Get Visible() As Boolean
Attribute Visible.VB_Description = "A Boolean indicating whether or not the GraphLabel object is visible  "
Attribute Visible.VB_HelpID = 2394
    Visible = mvarVisible
End Property
Public Property Let Visible(ByVal vData As Boolean)
    mvarVisible = vData
End Property


Private Sub Class_Initialize()
   Set mvarFont = New CFont
   Set mvarParent = Nothing
   
   mvarVisible = True
   mvarBackColor = -1
End Sub

Private Sub Class_Terminate()
   If Not (mvarFont Is Nothing) Then
      Set mvarFont = Nothing
   End If
End Sub
