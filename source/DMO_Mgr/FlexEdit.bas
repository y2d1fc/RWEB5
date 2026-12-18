Attribute VB_Name = "FlexEdit"
Option Explicit
Public Const kFG_L = 1
Public Const kFG_H = 2
Public Const kFG_Sx = 3
Public Const kFG_Up = 4
Public Const kFG_Rx = 5
Public Const kFG_Down = 6
Public Const kFG_Row = 7
Public Const kFG_Col = 8
Public Const kEti_mRow = 9
Public Const kEti_mCol = 10
Public Const kEti_L = 11
Public Const kEti_H = 12
Public Const kOff_X = 13
Public Const kOff_Y = 14

Public Enum iPropG
    am_Bool = 1
    am_Long = 2
    am_Dec = 4
    am_Date = 8
    am_String = 16
End Enum
Public Type elemFlexG
    sField As String
    vVal As Variant
    iType As iPropG
    iLen As Integer
End Type
Public Type LayOutG
    dDB As Boolean
    sField As String
    bVisib As Boolean
    bComp As Boolean
    bStrong As Boolean
    xPos As Integer
    yPos As Integer
    iLen As Integer
    iType As iPropG
    bForce As Boolean
End Type
Public Type rptPage
    sName As String
    iHeight As Long
    iWidth As Long
    iPageBreak As Long
End Type
Public Type PageElement
    sName As String
    vVal As Variant
    iType As iPropG
    iLen As Integer
End Type
