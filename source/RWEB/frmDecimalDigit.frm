VERSION 5.00
Object = "{77DDF307-D82B-4757-8B3A-106EC9D75D4B}#8.0#0"; "tdbg8.ocx"
Begin VB.Form frmDecimalDigit 
   Caption         =   "Set Decimal Digits"
   ClientHeight    =   6750
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9585
   LinkTopic       =   "Form1"
   ScaleHeight     =   6750
   ScaleWidth      =   9585
   StartUpPosition =   3  'Windows Default
   Begin TrueDBGrid80.TDBGrid tdbgDecimalDigits 
      Align           =   1  'Align Top
      Height          =   6240
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   9585
      _ExtentX        =   16907
      _ExtentY        =   11007
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Project"
      Columns(0).DataField=   "Project_ID"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Table"
      Columns(1).DataField=   "TableName"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Field"
      Columns(2).DataField=   "FieldName"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   1
      Columns(3)._MaxComboItems=   5
      Columns(3).ValueItems(0)._DefaultItem=   0
      Columns(3).ValueItems(0).Value=   "0"
      Columns(3).ValueItems(0).Value.vt=   8
      Columns(3).ValueItems(0).DisplayValue=   "0"
      Columns(3).ValueItems(0).DisplayValue.vt=   8
      Columns(3).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(1)._DefaultItem=   0
      Columns(3).ValueItems(1).Value=   "1"
      Columns(3).ValueItems(1).Value.vt=   8
      Columns(3).ValueItems(1).DisplayValue=   "1"
      Columns(3).ValueItems(1).DisplayValue.vt=   8
      Columns(3).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(2)._DefaultItem=   0
      Columns(3).ValueItems(2).Value=   "2"
      Columns(3).ValueItems(2).Value.vt=   8
      Columns(3).ValueItems(2).DisplayValue=   "2"
      Columns(3).ValueItems(2).DisplayValue.vt=   8
      Columns(3).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(3)._DefaultItem=   0
      Columns(3).ValueItems(3).Value=   "3"
      Columns(3).ValueItems(3).Value.vt=   8
      Columns(3).ValueItems(3).DisplayValue=   "3"
      Columns(3).ValueItems(3).DisplayValue.vt=   8
      Columns(3).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(4)._DefaultItem=   0
      Columns(3).ValueItems(4).Value=   "4"
      Columns(3).ValueItems(4).Value.vt=   8
      Columns(3).ValueItems(4).DisplayValue=   "4"
      Columns(3).ValueItems(4).DisplayValue.vt=   8
      Columns(3).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(5)._DefaultItem=   0
      Columns(3).ValueItems(5).Value=   "5"
      Columns(3).ValueItems(5).Value.vt=   8
      Columns(3).ValueItems(5).DisplayValue=   "5"
      Columns(3).ValueItems(5).DisplayValue.vt=   8
      Columns(3).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(6)._DefaultItem=   0
      Columns(3).ValueItems(6).Value=   "6"
      Columns(3).ValueItems(6).Value.vt=   8
      Columns(3).ValueItems(6).DisplayValue=   "6"
      Columns(3).ValueItems(6).DisplayValue.vt=   8
      Columns(3).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(7)._DefaultItem=   0
      Columns(3).ValueItems(7).Value=   "7"
      Columns(3).ValueItems(7).Value.vt=   8
      Columns(3).ValueItems(7).DisplayValue=   "7"
      Columns(3).ValueItems(7).DisplayValue.vt=   8
      Columns(3).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(8)._DefaultItem=   0
      Columns(3).ValueItems(8).Value=   "8"
      Columns(3).ValueItems(8).Value.vt=   8
      Columns(3).ValueItems(8).DisplayValue=   "8"
      Columns(3).ValueItems(8).DisplayValue.vt=   8
      Columns(3).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems(9)._DefaultItem=   0
      Columns(3).ValueItems(9).Value=   "9"
      Columns(3).ValueItems(9).Value.vt=   8
      Columns(3).ValueItems(9).DisplayValue=   "9"
      Columns(3).ValueItems(9).DisplayValue.vt=   8
      Columns(3).ValueItems(9)._PropDict=   "_DefaultItem,517,2"
      Columns(3).ValueItems.Count=   10
      Columns(3).Caption=   "Metric"
      Columns(3).DataField=   "Metric"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   1
      Columns(4)._MaxComboItems=   5
      Columns(4).ValueItems(0)._DefaultItem=   0
      Columns(4).ValueItems(0).Value=   "0"
      Columns(4).ValueItems(0).Value.vt=   8
      Columns(4).ValueItems(0).DisplayValue=   "0"
      Columns(4).ValueItems(0).DisplayValue.vt=   8
      Columns(4).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(1)._DefaultItem=   0
      Columns(4).ValueItems(1).Value=   "1"
      Columns(4).ValueItems(1).Value.vt=   8
      Columns(4).ValueItems(1).DisplayValue=   "1"
      Columns(4).ValueItems(1).DisplayValue.vt=   8
      Columns(4).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(2)._DefaultItem=   0
      Columns(4).ValueItems(2).Value=   "2"
      Columns(4).ValueItems(2).Value.vt=   8
      Columns(4).ValueItems(2).DisplayValue=   "2"
      Columns(4).ValueItems(2).DisplayValue.vt=   8
      Columns(4).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(3)._DefaultItem=   0
      Columns(4).ValueItems(3).Value=   "3"
      Columns(4).ValueItems(3).Value.vt=   8
      Columns(4).ValueItems(3).DisplayValue=   "3"
      Columns(4).ValueItems(3).DisplayValue.vt=   8
      Columns(4).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(4)._DefaultItem=   0
      Columns(4).ValueItems(4).Value=   "4"
      Columns(4).ValueItems(4).Value.vt=   8
      Columns(4).ValueItems(4).DisplayValue=   "4"
      Columns(4).ValueItems(4).DisplayValue.vt=   8
      Columns(4).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(5)._DefaultItem=   0
      Columns(4).ValueItems(5).Value=   "5"
      Columns(4).ValueItems(5).Value.vt=   8
      Columns(4).ValueItems(5).DisplayValue=   "5"
      Columns(4).ValueItems(5).DisplayValue.vt=   8
      Columns(4).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(6)._DefaultItem=   0
      Columns(4).ValueItems(6).Value=   "6"
      Columns(4).ValueItems(6).Value.vt=   8
      Columns(4).ValueItems(6).DisplayValue=   "6"
      Columns(4).ValueItems(6).DisplayValue.vt=   8
      Columns(4).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(7)._DefaultItem=   0
      Columns(4).ValueItems(7).Value=   "7"
      Columns(4).ValueItems(7).Value.vt=   8
      Columns(4).ValueItems(7).DisplayValue=   "7"
      Columns(4).ValueItems(7).DisplayValue.vt=   8
      Columns(4).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(8)._DefaultItem=   0
      Columns(4).ValueItems(8).Value=   "8"
      Columns(4).ValueItems(8).Value.vt=   8
      Columns(4).ValueItems(8).DisplayValue=   "8"
      Columns(4).ValueItems(8).DisplayValue.vt=   8
      Columns(4).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems(9)._DefaultItem=   0
      Columns(4).ValueItems(9).Value=   "9"
      Columns(4).ValueItems(9).Value.vt=   8
      Columns(4).ValueItems(9).DisplayValue=   "9"
      Columns(4).ValueItems(9).DisplayValue.vt=   8
      Columns(4).ValueItems(9)._PropDict=   "_DefaultItem,517,2"
      Columns(4).ValueItems.Count=   10
      Columns(4).Caption=   "Imperial"
      Columns(4).DataField=   "Imperial"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   1
      Columns(5)._MaxComboItems=   5
      Columns(5).ValueItems(0)._DefaultItem=   0
      Columns(5).ValueItems(0).Value=   "0"
      Columns(5).ValueItems(0).Value.vt=   8
      Columns(5).ValueItems(0).DisplayValue=   "0"
      Columns(5).ValueItems(0).DisplayValue.vt=   8
      Columns(5).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(1)._DefaultItem=   0
      Columns(5).ValueItems(1).Value=   "1"
      Columns(5).ValueItems(1).Value.vt=   8
      Columns(5).ValueItems(1).DisplayValue=   "1"
      Columns(5).ValueItems(1).DisplayValue.vt=   8
      Columns(5).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(2)._DefaultItem=   0
      Columns(5).ValueItems(2).Value=   "2"
      Columns(5).ValueItems(2).Value.vt=   8
      Columns(5).ValueItems(2).DisplayValue=   "2"
      Columns(5).ValueItems(2).DisplayValue.vt=   8
      Columns(5).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(3)._DefaultItem=   0
      Columns(5).ValueItems(3).Value=   "3"
      Columns(5).ValueItems(3).Value.vt=   8
      Columns(5).ValueItems(3).DisplayValue=   "3"
      Columns(5).ValueItems(3).DisplayValue.vt=   8
      Columns(5).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(4)._DefaultItem=   0
      Columns(5).ValueItems(4).Value=   "4"
      Columns(5).ValueItems(4).Value.vt=   8
      Columns(5).ValueItems(4).DisplayValue=   "4"
      Columns(5).ValueItems(4).DisplayValue.vt=   8
      Columns(5).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(5)._DefaultItem=   0
      Columns(5).ValueItems(5).Value=   "5"
      Columns(5).ValueItems(5).Value.vt=   8
      Columns(5).ValueItems(5).DisplayValue=   "5"
      Columns(5).ValueItems(5).DisplayValue.vt=   8
      Columns(5).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(6)._DefaultItem=   0
      Columns(5).ValueItems(6).Value=   "6"
      Columns(5).ValueItems(6).Value.vt=   8
      Columns(5).ValueItems(6).DisplayValue=   "6"
      Columns(5).ValueItems(6).DisplayValue.vt=   8
      Columns(5).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(7)._DefaultItem=   0
      Columns(5).ValueItems(7).Value=   "7"
      Columns(5).ValueItems(7).Value.vt=   8
      Columns(5).ValueItems(7).DisplayValue=   "7"
      Columns(5).ValueItems(7).DisplayValue.vt=   8
      Columns(5).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(8)._DefaultItem=   0
      Columns(5).ValueItems(8).Value=   "8"
      Columns(5).ValueItems(8).Value.vt=   8
      Columns(5).ValueItems(8).DisplayValue=   "8"
      Columns(5).ValueItems(8).DisplayValue.vt=   8
      Columns(5).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems(9)._DefaultItem=   0
      Columns(5).ValueItems(9).Value=   "9"
      Columns(5).ValueItems(9).Value.vt=   8
      Columns(5).ValueItems(9).DisplayValue=   "9"
      Columns(5).ValueItems(9).DisplayValue.vt=   8
      Columns(5).ValueItems(9)._PropDict=   "_DefaultItem,517,2"
      Columns(5).ValueItems.Count=   10
      Columns(5).Caption=   "API"
      Columns(5).DataField=   "API"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   1
      Columns(6)._MaxComboItems=   5
      Columns(6).ValueItems(0)._DefaultItem=   0
      Columns(6).ValueItems(0).Value=   "0"
      Columns(6).ValueItems(0).Value.vt=   8
      Columns(6).ValueItems(0).DisplayValue=   "0"
      Columns(6).ValueItems(0).DisplayValue.vt=   8
      Columns(6).ValueItems(0)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(1)._DefaultItem=   0
      Columns(6).ValueItems(1).Value=   "1"
      Columns(6).ValueItems(1).Value.vt=   8
      Columns(6).ValueItems(1).DisplayValue=   "1"
      Columns(6).ValueItems(1).DisplayValue.vt=   8
      Columns(6).ValueItems(1)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(2)._DefaultItem=   0
      Columns(6).ValueItems(2).Value=   "2"
      Columns(6).ValueItems(2).Value.vt=   8
      Columns(6).ValueItems(2).DisplayValue=   "2"
      Columns(6).ValueItems(2).DisplayValue.vt=   8
      Columns(6).ValueItems(2)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(3)._DefaultItem=   0
      Columns(6).ValueItems(3).Value=   "3"
      Columns(6).ValueItems(3).Value.vt=   8
      Columns(6).ValueItems(3).DisplayValue=   "3"
      Columns(6).ValueItems(3).DisplayValue.vt=   8
      Columns(6).ValueItems(3)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(4)._DefaultItem=   0
      Columns(6).ValueItems(4).Value=   "4"
      Columns(6).ValueItems(4).Value.vt=   8
      Columns(6).ValueItems(4).DisplayValue=   "4"
      Columns(6).ValueItems(4).DisplayValue.vt=   8
      Columns(6).ValueItems(4)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(5)._DefaultItem=   0
      Columns(6).ValueItems(5).Value=   "5"
      Columns(6).ValueItems(5).Value.vt=   8
      Columns(6).ValueItems(5).DisplayValue=   "5"
      Columns(6).ValueItems(5).DisplayValue.vt=   8
      Columns(6).ValueItems(5)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(6)._DefaultItem=   0
      Columns(6).ValueItems(6).Value=   "6"
      Columns(6).ValueItems(6).Value.vt=   8
      Columns(6).ValueItems(6).DisplayValue=   "6"
      Columns(6).ValueItems(6).DisplayValue.vt=   8
      Columns(6).ValueItems(6)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(7)._DefaultItem=   0
      Columns(6).ValueItems(7).Value=   "7"
      Columns(6).ValueItems(7).Value.vt=   8
      Columns(6).ValueItems(7).DisplayValue=   "7"
      Columns(6).ValueItems(7).DisplayValue.vt=   8
      Columns(6).ValueItems(7)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems(8)._DefaultItem=   0
      Columns(6).ValueItems(8).Value=   "8"
      Columns(6).ValueItems(8).Value.vt=   8
      Columns(6).ValueItems(8).DisplayValue=   "8"
      Columns(6).ValueItems(8).DisplayValue.vt=   8
      Columns(6).ValueItems(8)._PropDict=   "_DefaultItem,517,2"
      Columns(6).ValueItems.Count=   9
      Columns(6).Caption=   "Custom"
      Columns(6).DataField=   "Custom"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   7
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   503
      Splits(0).DividerColor=   13160660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=7"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0).Visible=0"
      Splits(0)._ColumnProps(5)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(6)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(7)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(8)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(9)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(10)=   "Column(1).Merge=2"
      Splits(0)._ColumnProps(11)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(12)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(13)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(14)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(15)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(16)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(18)=   "Column(3).Button=1"
      Splits(0)._ColumnProps(19)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(20)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(21)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(22)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(23)=   "Column(4).Button=1"
      Splits(0)._ColumnProps(24)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(25)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(26)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(28)=   "Column(5).Button=1"
      Splits(0)._ColumnProps(29)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(30)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(31)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(33)=   "Column(6).Button=1"
      Splits(0)._ColumnProps(34)=   "Column(6).Order=7"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DataMode        =   2
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   -2147483633
      RowDividerColor =   13160660
      RowSubDividerColor=   13160660
      DirectionAfterEnter=   0
      DirectionAfterTab=   0
      MaxRows         =   250000
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=2,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bgcolor=&HFEF8A7&"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(20)  =   "Splits(0).Style:id=13,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=46,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=50,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=58,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(6).Style:id=62,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
      _StyleDefs(60)  =   "Named:id=33:Normal"
      _StyleDefs(61)  =   ":id=33,.parent=0"
      _StyleDefs(62)  =   "Named:id=34:Heading"
      _StyleDefs(63)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(64)  =   ":id=34,.wraptext=-1"
      _StyleDefs(65)  =   "Named:id=35:Footing"
      _StyleDefs(66)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(67)  =   "Named:id=36:Selected"
      _StyleDefs(68)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(69)  =   "Named:id=37:Caption"
      _StyleDefs(70)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(71)  =   "Named:id=38:HighlightRow"
      _StyleDefs(72)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(73)  =   "Named:id=39:EvenRow"
      _StyleDefs(74)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(75)  =   "Named:id=40:OddRow"
      _StyleDefs(76)  =   ":id=40,.parent=33"
      _StyleDefs(77)  =   "Named:id=41:RecordSelector"
      _StyleDefs(78)  =   ":id=41,.parent=34"
      _StyleDefs(79)  =   "Named:id=42:FilterBar"
      _StyleDefs(80)  =   ":id=42,.parent=33"
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "&Close"
      Height          =   360
      Left            =   8190
      TabIndex        =   0
      Top             =   6315
      Width           =   1320
   End
End
Attribute VB_Name = "frmDecimalDigit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rs_DecimalDigits As ADODB.Recordset
Dim ThisModule As String
Dim DataChanged As Boolean
Public ProjectID As String


Private Sub Form_Activate()
   HandleEmptyGrid
End Sub

Private Sub Form_Load()
   Dim sSql As String
  
   sSql = "select Project_ID, TableName, FieldName, Metric, Imperial, API, Custom " _
          & "from tbl_Decimal_Digits " _
          & "where Project_ID = " & SqlGUID(ProjectID) & "" _
          & "Order by TableName, FieldName "
          
   Set rs_DecimalDigits = New ADODB.Recordset
   rs_DecimalDigits.CursorLocation = adUseClient
   RWEB_Open
   rs_DecimalDigits.open sSql, cnRweb, adOpenStatic, adLockBatchOptimistic, adCmdText
   Set rs_DecimalDigits.ActiveConnection = Nothing
   RWEB_Close
   
   ' Setup TDBgrid
    MaxRow = rs_DecimalDigits.RecordCount
    MaxCol = 7
    
    tdbgDecimalDigits.ReBind
    If MaxRow > 0 Then
      rs_DecimalDigits.MoveLast
      tdbgDecimalDigits.Bookmark = MakeBookmark(rs_DecimalDigits.AbsolutePosition)
    End If
   
   
End Sub

Private Sub HandleEmptyGrid()
    On Error GoTo err_handler
    
    If (rs_DecimalDigits.RecordCount = 0) Then
      MsgBox "There are no decimal digit.", vbOKOnly
      btnOK_Click
    End If
    
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".HandleEmptyGrid"
    LogError Err.Number, Err.Description, ThisModule
    Resume exit_sub
  
End Sub

Private Sub btnOK_Click()

  On Error GoTo err_handler
  
  If DataChanged Then
    RWEB_Open
    Set rs_DecimalDigits.ActiveConnection = cnRweb
    rs_DecimalDigits.Update
    rs_DecimalDigits.UpdateBatch
    Set rs_DecimalDigits.ActiveConnection = Nothing
    RWEB_Close
  End If
  
  Unload Me
  
exit_sub:
   RWEB_Close
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".btnOK_Click"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
      
End Sub

Private Sub Form_Unload(Cancel As Integer)
   On Error Resume Next
   rs_DecimalDigits.Close
   Set rs_DecimalDigits = Nothing
   rs_DecimalDigits.Close
   Set rs_DecimalDigits = Nothing
End Sub

Private Sub tdbgDecimalDigits_Error(ByVal DataError As Integer, Response As Integer)
   Dim lError As Long
    
    If DataError = 16389 Then
        Response = 0  'data error generated by cancel delete
    Else
        lError = DataError
        LogError lError, tdbgDecimalDigits.ErrorText, Me.Name & ".tdbgDecimalDigits_Error (TrueDBGrid)"
        Response = 0
    End If
End Sub

Private Sub tdbgDecimalDigits_LostFocus()
  If tdbgDecimalDigits.DataChanged Then tdbgDecimalDigits.Update
End Sub

'Private Sub SetRowCombos()
'  On Error GoTo err_handler
'
'  Set tddDecimalDigits.dataSource = rs_Projects
'
'exit_sub:
'  Exit Sub
'
'err_handler:
'  LogError Err.Number, Err.Description, Me.Name & ".SetRowCombos"
'  Resume Next 'exit_sub
'End Sub

Private Sub tdbgDecimalDigits_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
  Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(tdbgDecimalDigits.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_DecimalDigits.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".tdbgDecimalDigits_RowColChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
    
    
End Sub

Private Sub tdbgDecimalDigits_SelChange(Cancel As Integer)
   Dim rpos As Long
  
  On Error GoTo err_handler
  
  rpos = IndexFromBookmark(tdbgDecimalDigits.GetBookmark(0), 0)
  If rpos >= abs_Start Then _
    rs_DecimalDigits.AbsolutePosition = rpos
  
exit_sub:
  Exit Sub
  
err_handler:
  ThisModule = Me.Name & ".tdbgDecimalDigits_SelChange"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
  
End Sub

Private Sub tdbgDecimalDigits_UnboundReadDataEx(ByVal RowBuf As TrueDBGrid80.RowBuffer, StartLocation As Variant, ByVal OffSet As Long, ApproximatePosition As Long)
    Dim ColIndex As Integer, j As Integer
    Dim RowsFetched As Integer, i As Long
    Dim NewPosition As Long, Bookmark As Variant
    
    On Error GoTo err_handler

    RowsFetched = 0
    
    For i = 0 To RowBuf.RowCount - 1
        ' Get the bookmark of the next available row
        Bookmark = GetRelativeBookmark(StartLocation, _
                   OffSet + i)
    
        ' If the next row is BOF or EOF, then stop fetching
        ' and return any rows fetched up to this point.
        If IsNull(Bookmark) Then Exit For
    
        ' Place the record data into the row buffer

        For j = 0 To RowBuf.ColumnCount - 1
            ColIndex = RowBuf.ColumnIndex(i, j)
            RowBuf.value(i, j) = GetUserData(Bookmark, _
                                 ColIndex)
        Next j
    
        ' Set the bookmark for the row
        RowBuf.Bookmark(i) = Bookmark
    
        ' Increment the count of fetched rows
        RowsFetched = RowsFetched + 1
    Next i
    
' Tell the grid how many rows were fetched
    RowBuf.RowCount = RowsFetched

    
' Set the approximate scroll bar position. Only
' nonnegative values of IndexFromBookmark() are valid.
    NewPosition = IndexFromBookmark(StartLocation, OffSet)
    If NewPosition >= 0 Then _
              ApproximatePosition = NewPosition
      tdbgDecimalDigits.ApproxCount = MaxRow
exit_sub:
  Exit Sub
  
err_handler:
    ThisModule = Me.Name & ".tdbgDecimalDigits_UnboundReadDataEx"
  LogError Err.Number, Err.Description, ThisModule
  Resume exit_sub
       
End Sub

'Private Sub tdbgDecimalDigits_UnboundWriteData(ByVal RowBuf As TrueOleDBGrid60.RowBuffer, WriteLocation As Variant)
'Dim i As Integer, icount As Integer
'
'    On Error GoTo err_handler
'
'    'Loop over all the columns of the row, storing
'    'all values
'    icount = 0
'    For i = 0 To RowBuf.ColumnCount - 1
'        If Not IsNull(RowBuf.value(0, i)) Then
'            If Not StoreUserData(WriteLocation, i, RowBuf.value(0, i)) Then
'                RowBuf.RowCount = 0 ' Tell the grid the
'                                    ' update failed, so
'            Else                    ' exit the event.
'               icount = icount + 1
'            End If
'        End If
'    Next i
'
'    If icount > 0 Then
'      rs_DecimalDigits.Update
'      DataChanged = True
'    End If
'
'exit_sub:
'    Exit Sub
'
'err_handler:
'    LogError Err.Number, Err.Description, Me.Name & ".tdbgUnits_UnboundWriteData"
'    Resume exit_sub
'
'End Sub

Private Function StoreUserData(Bookmark As Variant, Col As Integer, Userval As Variant) As Boolean
' StoreUserData is called from UnboundWriteData to
' write the newly changed information in the grid to
' the array.  This function is called once for each
' field that needs to be stored.  The grid cell that
' this function is called to store is referenced in
' the same way as in GetUserData.

Dim index As Long
    On Error GoTo err_handler
    
    'Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null
        ' to indicate failure
        StoreUserData = False
    Else
       
       rs_DecimalDigits.AbsolutePosition = index
       
       Select Case Col
          Case 0: rs_DecimalDigits![project_id] = Userval
          Case 1: rs_DecimalDigits![TableName] = Userval
          Case 2: rs_DecimalDigits![FieldName] = Userval
          Case 3: rs_DecimalDigits![Metric] = Userval
          Case 4: rs_DecimalDigits![Imperial] = Userval
          Case 5: rs_DecimalDigits![API] = Userval
          Case 6: rs_DecimalDigits![Custom] = Userval
          Case Else
            ' this should not have happened!
        End Select
        
        StoreUserData = True
    End If
    
exit_function:
    Exit Function
    
err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".StoreUserData"
    Resume Next 'exit_function
    
End Function

Private Function GetUserData(Bookmark As Variant, Col As Integer) As Variant
    Dim index As Long, bm As Variant
    
    On Error GoTo Error_Handler
        
'   Figure out which row the bookmark refers to
    index = IndexFromBookmark(Bookmark, 0)
    
    If index < abs_Start Or index >= MaxRow + abs_Start Or _
        Col < 0 Or Col >= MaxCol Then
        ' Cell position is invalid, so just return null to
        ' indicate failure
        GetUserData = Null
    Else
        rs_DecimalDigits.AbsolutePosition = index
        Select Case Col
          Case 0
            GetUserData = rs_DecimalDigits.fields("Project_ID").value
          Case 1
            GetUserData = rs_DecimalDigits.fields("TableName").value
          Case 2
            GetUserData = rs_DecimalDigits.fields("FieldName").value
          Case 3
            GetUserData = rs_DecimalDigits.fields("Metric").value
          Case 4
            GetUserData = rs_DecimalDigits.fields("Imperial").value
          Case 5
            GetUserData = rs_DecimalDigits.fields("API").value
          Case 6
            GetUserData = rs_DecimalDigits.fields("Custom").value
        End Select
    End If
    
exit_function:
    Exit Function
       
Error_Handler:
   If Err.Number = 3021 Then
      'Ignore the error if BOF or EOF
      GetUserData = Null
   Else
      ThisModule = Me.Name & ".GetUserData"
      LogError Err.Number, Err.Description, ThisModule
   End If
   Resume exit_function
  
End Function

Private Sub tdbgDecimalDigits_UnboundWriteData(ByVal RowBuf As TrueDBGrid80.RowBuffer, WriteLocation As Variant)
   Dim i As Integer, icount As Integer

    On Error GoTo err_handler

    'Loop over all the columns of the row, storing
    'all values
    icount = 0
    For i = 0 To RowBuf.ColumnCount - 1
        If Not IsNull(RowBuf.value(0, i)) Then
            If Not StoreUserData(WriteLocation, i, RowBuf.value(0, i)) Then
                RowBuf.RowCount = 0 ' Tell the grid the
                                    ' update failed, so
            Else                    ' exit the event.
               icount = icount + 1
            End If
        End If
    Next i

    If icount > 0 Then
      rs_DecimalDigits.Update
      DataChanged = True
    End If

exit_sub:
    Exit Sub

err_handler:
    LogError Err.Number, Err.Description, Me.Name & ".tdbgUnits_UnboundWriteData"
    Resume exit_sub
End Sub


