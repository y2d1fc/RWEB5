VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CDefinitions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_HelpID = 2512
Attribute VB_Description="PDSIGraphing.CDefinitions"
Option Explicit


' ##SUMMARY Series ShapeType types
Public Enum ShapeTypeConstants
   ' ##MEMBER stCircle Filled Circle
   stCircle = 1
   
   ' ##MEMBER stBox Filled Box
   stBox
   
   ' ##MEMBER stDiamond Filled Diamond
   stDiamond
   
   ' ##MEMBER stCross Asterisk (*)
   stCross
   
   ' ##MEMBER stTriangle Filled Triangle
   stTriangle
   
   ' ##MEMBER stTube Open Circle
   stTube
   
   ' ##MEMBER stTriangleDn Filled Triangle oriented down
   stTriangleDn
   
   ' ##MEMBER stTriangleLeft Filled Triangle oriented left
   stTriangleLeft
   
   ' ##MEMBER stTriangleRight Filled Triangle oriented right
   stTriangleRight
   
   ' ##MEMBER stBoxOpen Open Box
   stBoxOpen
   
   ' ##MEMBER stDiamondOpen Open Diamond
   stDiamondOpen
   
   ' ##MEMBER stTriangleOpen Open Triangle
   stTriangleOpen
   
   ' ##MEMBER stTriangleDnOpen Open Trianlge oriented down
   stTriangleDnOpen
   
   ' ##MEMBER stTriangleLeftOpen Open Triangle oriented left
   stTriangleLeftOpen
   
   ' ##MEMBER stTriangleRightOpen Open Triangle oriented right
   stTriangleRightOpen
   
   ' ##MEMBER stPlus Plus +
   stPlus
   
   ' ##MEMBER stCrossX Cross X
   stCrossX
   
   ' ##MEMBER stTickXAxis Plotted as a tick on the X axis
   stTickXAxis = 50
   
   ' ##MEMBER stTickYAxis Plotted as a tick on the Y axis
   stTickYAxis
   
   ' ##MEMBER stLine Plotted as continuous line connecting points
   stLine = 60
End Enum


' ##SUMMARY DrawStyle property constants
Public Enum DrawStyleConstants
   ' ##MEMBER vbSolid Solid
   vbSolid = 0
   
   ' ##MEMBER vbDash Dash
   vbDash = 1
   
   ' ##MEMBER vbDot Dot
   vbDot = 2
   
   ' ##MEMBER vbDashDot Dash-dot
   vbDashDot = 3
   
   ' ##MEMBER vbDashDotDot Dash-dot-dot
   vbDashDotDot = 4
End Enum


'##SUMMARY Axis TickMark types
Public Enum TickMarkConstants
   ' ##MEMBER tmNone No tick marks
   tmNone = 0
   
   ' ##MEMBER tmInside Tick marks inside plot area
   tmInside
   
   ' ##MEMBER tmOutside Tick marks outside plot area
   tmOutside
   
   ' ##MEMBER tmCross Tick marks inside and outside plot area
   tmCross
End Enum


' ##SUMMARY Series point data label type masks
Public Enum DataLabelConstants
   ' ##MEMBER dlNothing Show nothing
   dlNothing = 0
   
   ' ##MEMBER dlSeriesLabel Show series label
   dlSeriesLabel = 1
   
   ' ##MEMBER dlXValue Show X value
   dlXValue = 2
   
   ' ##MEMBER dlYValue Show Y value
   dlYValue = 4
End Enum


' ##SUMMARY Horizontal alignment types
Public Enum HAlignConstants
   ' ##MEMBER hAlignNone No Alignment
   hAlignNone = 0
   
   ' ##MEMBER hAlignLeft Align left
   hAlignLeft
   
   ' ##MEMBER hAlignCenter Align Center
   hAlignCenter
   
   ' ##MEMBER hAlignRight Align Right
   hAlignRight
End Enum


' ##SUMMARY Vertical alignment types
Public Enum VAlignConstants
   ' ##MEMBER vAlignNone No alignment
   vAlignNone = 0
   
   ' ##MEMBER vAlignTop Align to top
   vAlignTop
   
   ' ##MEMBER vAlignBottom Align to bottom
   vAlignBottom
   
   ' ##MEMBER vAlignCenter Align to center
   vAlignCenter
End Enum


' ##SUMMARY Trend line label contents types
Public Enum TrendLabelConstants
   ' ##MEMBER tlNothing Nothing
   tlNothing = 0
   
   ' ##MEMBER tlGradient Gradient
   tlGradient = 1
   
   ' ##MEMBER tlUser User supplied
   tlUser = 2
   
   ' ##MEMBER tlFunction Calculated
   tlFunction = 3
End Enum


' ##SUMMARY Horizontal Positioning types
Public Enum HPositionConstants
   ' ##MEMBER hPositionNone No positioning
   hPositionNone = 0
   
   ' ##MEMBER hPositionLeft Position at Left
   hPositionLeft
   
   ' ##MEMBER hPositionRight Position at Right
   hPositionRight
   
   ' ##MEMBER hPositionOffsetLeft Position Offset Left
   hPositionOffsetLeft
   
   ' ##MEMBER hPositionOffsetRight Position Offset Right
   hPositionOffsetRight
   
   ' ##MEMBER hPositionAlignLeft Position Align Left
   hPositionAlignLeft
   
   ' ##MEMBER hPositionAlignRight Position Align Right
   hPositionAlignRight
   
   ' ##MEMBER hPositionCenter Position at Center
   hPositionCenter
End Enum


' ##SUMMARY Vertical positioning types
Public Enum VPositionConstants
   
   ' ##MEMBER vPositionNone No positioning
   vPositionNone = 0
      
   ' ##MEMBER vPositionAbove Position Above
   vPositionAbove
      
   ' ##MEMBER vPositionBelow Position Below
   vPositionBelow
      
   ' ##MEMBER vPositionOffsetAbove Position Offset Above
   vPositionOffsetAbove
      
   ' ##MEMBER vPositionOffsetBelow Position Offset Below
   vPositionOffsetBelow
      
   ' ##MEMBER vPositionCenter Position at Center
   vPositionCenter
End Enum


' ##SUMMARY Text generation masks (for Pretest plots GraphLabel)
Public Enum TextMaskConstants
   ' ##MEMBER tmNothing No text generation
   tmNothing = &H0&
   
   ' ##MEMBER tmWellName Well name
   tmWellName = &H1&
   
   ' ##MEMBER tmSuite Logging suite
   tmSuite = &H2&
   
   ' ##MEMBER tmView Pretest plot view name
   tmView = &H4&
   
   ' ##MEMBER tmAuthor View Author
   tmAuthor = &H8&
   
   ' ##MEMBER tmCreated Date view created
   tmCreated = &H10&
   
   ' ##MEMBER tmModified Date view modified
   tmModified = &H20&
   
   ' ##MEMBER tmUser User specified
   tmUser = &H8000&
End Enum


' ##SUMMARY Line Type Constants
Public Enum LineTypeConstants
   ' ##MEMBER ltNothing No line type specified
   ltNothing = 0
   
   ' ##MEMBER ltHorizontal Horizontal line
   ltHorizontal = 1
   
   ' ##MEMBER ltVertical Vertical line
   ltVertical = 2
End Enum


