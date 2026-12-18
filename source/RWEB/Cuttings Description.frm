VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmDetailedCuttings 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Detailed Cuttings Descriptions"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9810
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   9810
   Begin VB.CommandButton btnCancel 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5160
      TabIndex        =   64
      Top             =   6720
      Width           =   1095
   End
   Begin VB.CommandButton btnOK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3840
      TabIndex        =   63
      Top             =   6720
      Width           =   1095
   End
   Begin VB.Frame Frame4 
      Caption         =   "Descriptive Elements"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3135
      Left            =   120
      TabIndex        =   10
      Top             =   1320
      Width           =   9495
      Begin TabDlg.SSTab tabElements 
         Height          =   2775
         Left            =   120
         TabIndex        =   11
         Top             =   240
         Width           =   9255
         _ExtentX        =   16325
         _ExtentY        =   4895
         _Version        =   327681
         Tabs            =   10
         Tab             =   9
         TabsPerRow      =   5
         TabHeight       =   520
         TabCaption(0)   =   "1 - COLOUR"
         Tab(0).ControlEnabled=   0   'False
         Tab(0).Control(0)=   "txtColour"
         Tab(0).Control(1)=   "Frame5"
         Tab(0).Control(1).Enabled=   0   'False
         Tab(0).Control(2)=   "cmdAdd(0)"
         Tab(0).Control(3)=   "cmdUndo(0)"
         Tab(0).ControlCount=   4
         TabCaption(1)   =   "2 - HARDNESS"
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "cmdUndo(1)"
         Tab(1).Control(1)=   "cmdAdd(1)"
         Tab(1).Control(2)=   "lstHardness(1)"
         Tab(1).Control(3)=   "lstHardness(0)"
         Tab(1).Control(4)=   "Frame6"
         Tab(1).Control(4).Enabled=   0   'False
         Tab(1).Control(5)=   "Label7"
         Tab(1).Control(5).Enabled=   0   'False
         Tab(1).Control(6)=   "Label6"
         Tab(1).Control(6).Enabled=   0   'False
         Tab(1).ControlCount=   7
         TabCaption(2)   =   "3 -  FRACTURE"
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "cmdAdd(2)"
         Tab(2).Control(1)=   "cmdUndo(2)"
         Tab(2).Control(2)=   "Frame1"
         Tab(2).Control(2).Enabled=   0   'False
         Tab(2).Control(3)=   "lstFracture(1)"
         Tab(2).Control(4)=   "lstFracture(0)"
         Tab(2).Control(5)=   "Range(9)"
         Tab(2).Control(5).Enabled=   0   'False
         Tab(2).Control(6)=   "Range(11)"
         Tab(2).Control(6).Enabled=   0   'False
         Tab(2).ControlCount=   7
         TabCaption(3)   =   "4 - TEXTURE"
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "cmdAdd(3)"
         Tab(3).Control(1)=   "cmdUndo(3)"
         Tab(3).Control(2)=   "tabTexture"
         Tab(3).Control(2).Enabled=   0   'False
         Tab(3).ControlCount=   3
         TabCaption(4)   =   "5 - MATRIX"
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "cmdAdd(4)"
         Tab(4).Control(1)=   "cmdUndo(4)"
         Tab(4).Control(2)=   "Frame14"
         Tab(4).Control(2).Enabled=   0   'False
         Tab(4).Control(3)=   "Frame11"
         Tab(4).Control(3).Enabled=   0   'False
         Tab(4).ControlCount=   4
         TabCaption(5)   =   "6 - CEMENTATION"
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "tabCements"
         Tab(5).Control(0).Enabled=   0   'False
         Tab(5).Control(1)=   "cmdUndo(5)"
         Tab(5).Control(2)=   "cmdAdd(5)"
         Tab(5).ControlCount=   3
         TabCaption(6)   =   "7 - ACCESSORIES"
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "tabAccessories"
         Tab(6).Control(0).Enabled=   0   'False
         Tab(6).Control(1)=   "cmdUndo(6)"
         Tab(6).Control(2)=   "cmdAdd(6)"
         Tab(6).ControlCount=   3
         TabCaption(7)   =   "8 - FOSSILS"
         Tab(7).ControlEnabled=   0   'False
         Tab(7).Control(0)=   "tabFossils"
         Tab(7).Control(0).Enabled=   0   'False
         Tab(7).Control(1)=   "cmdUndo(7)"
         Tab(7).Control(2)=   "cmdAdd(7)"
         Tab(7).ControlCount=   3
         TabCaption(8)   =   "9 - POROSITY"
         Tab(8).ControlEnabled=   0   'False
         Tab(8).Control(0)=   "Label14(0)"
         Tab(8).Control(0).Enabled=   0   'False
         Tab(8).Control(1)=   "Label14(1)"
         Tab(8).Control(1).Enabled=   0   'False
         Tab(8).Control(2)=   "Label14(2)"
         Tab(8).Control(2).Enabled=   0   'False
         Tab(8).Control(3)=   "lstCarbonate"
         Tab(8).Control(4)=   "Frame7"
         Tab(8).Control(4).Enabled=   0   'False
         Tab(8).Control(5)=   "lstSiliciclastic"
         Tab(8).Control(6)=   "lstPorosity(0)"
         Tab(8).Control(7)=   "lstPorosity(1)"
         Tab(8).Control(8)=   "Frame10"
         Tab(8).Control(8).Enabled=   0   'False
         Tab(8).Control(9)=   "cmdUndo(8)"
         Tab(8).Control(10)=   "cmdAdd(8)"
         Tab(8).ControlCount=   11
         TabCaption(9)   =   "10 - SHOWS"
         Tab(9).ControlEnabled=   -1  'True
         Tab(9).Control(0)=   "tabFluorescence"
         Tab(9).Control(0).Enabled=   0   'False
         Tab(9).Control(1)=   "cmdUndo(9)"
         Tab(9).Control(1).Enabled=   0   'False
         Tab(9).Control(2)=   "cmdAdd(9)"
         Tab(9).Control(2).Enabled=   0   'False
         Tab(9).ControlCount=   3
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   9
            Left            =   7560
            TabIndex        =   290
            Top             =   600
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   9
            Left            =   8280
            TabIndex        =   289
            Top             =   600
            Width           =   735
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   8
            Left            =   -67560
            TabIndex        =   288
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   8
            Left            =   -66840
            TabIndex        =   287
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   7
            Left            =   -67560
            TabIndex        =   286
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   7
            Left            =   -66840
            TabIndex        =   285
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   6
            Left            =   -67440
            TabIndex        =   284
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   6
            Left            =   -66720
            TabIndex        =   283
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   5
            Left            =   -67560
            TabIndex        =   282
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   5
            Left            =   -66840
            TabIndex        =   281
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   4
            Left            =   -67560
            TabIndex        =   280
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   4
            Left            =   -66840
            TabIndex        =   279
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   3
            Left            =   -67560
            TabIndex        =   278
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   3
            Left            =   -66840
            TabIndex        =   277
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   2
            Left            =   -67680
            TabIndex        =   276
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   2
            Left            =   -66960
            TabIndex        =   275
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   1
            Left            =   -66840
            TabIndex        =   274
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   1
            Left            =   -67560
            TabIndex        =   273
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdUndo 
            Caption         =   "Undo"
            Height          =   255
            Index           =   0
            Left            =   -66840
            TabIndex        =   272
            Top             =   720
            Width           =   735
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add"
            Height          =   255
            Index           =   0
            Left            =   -67560
            TabIndex        =   271
            Top             =   720
            Width           =   735
         End
         Begin VB.Frame Frame1 
            Caption         =   "Frame1"
            Height          =   1575
            Left            =   -70200
            TabIndex        =   270
            Top             =   960
            Width           =   4095
         End
         Begin TabDlg.SSTab tabFluorescence 
            Height          =   1815
            Left            =   120
            TabIndex        =   241
            Top             =   840
            Width           =   8895
            _ExtentX        =   15690
            _ExtentY        =   3201
            _Version        =   327681
            Style           =   1
            Tabs            =   9
            Tab             =   3
            TabsPerRow      =   9
            TabHeight       =   503
            ForeColor       =   8388608
            TabCaption(0)   =   "Stain"
            Tab(0).ControlEnabled=   0   'False
            Tab(0).Control(0)=   "cmbHCDistribution"
            Tab(0).Control(1)=   "txtStainColour"
            Tab(0).Control(2)=   "Label18(1)"
            Tab(0).Control(2).Enabled=   0   'False
            Tab(0).Control(3)=   "Label18(0)"
            Tab(0).Control(3).Enabled=   0   'False
            Tab(0).ControlCount=   4
            TabCaption(1)   =   "Odour"
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "lstOdour"
            Tab(1).Control(1)=   "Label18(2)"
            Tab(1).Control(1).Enabled=   0   'False
            Tab(1).ControlCount=   2
            TabCaption(2)   =   "Direct Fluor"
            Tab(2).ControlEnabled=   0   'False
            Tab(2).Control(0)=   "Label18(3)"
            Tab(2).Control(0).Enabled=   0   'False
            Tab(2).Control(1)=   "Label18(4)"
            Tab(2).Control(1).Enabled=   0   'False
            Tab(2).Control(2)=   "Label18(5)"
            Tab(2).Control(2).Enabled=   0   'False
            Tab(2).Control(3)=   "Label18(6)"
            Tab(2).Control(3).Enabled=   0   'False
            Tab(2).Control(4)=   "Label18(7)"
            Tab(2).Control(4).Enabled=   0   'False
            Tab(2).Control(5)=   "cmbFluorPC"
            Tab(2).Control(6)=   "lstHCIntensity(0)"
            Tab(2).Control(7)=   "txtDirectUVColour"
            Tab(2).Control(8)=   "lstHCIntensity(1)"
            Tab(2).Control(9)=   "lstHCDistribution(0)"
            Tab(2).Control(10)=   "lstHCDistribution(1)"
            Tab(2).ControlCount=   11
            TabCaption(3)   =   " Cut Fluor"
            Tab(3).ControlEnabled=   -1  'True
            Tab(3).Control(0)=   "Label19(0)"
            Tab(3).Control(0).Enabled=   0   'False
            Tab(3).Control(1)=   "Label19(1)"
            Tab(3).Control(1).Enabled=   0   'False
            Tab(3).Control(2)=   "Label19(2)"
            Tab(3).Control(2).Enabled=   0   'False
            Tab(3).Control(3)=   "Label19(3)"
            Tab(3).Control(3).Enabled=   0   'False
            Tab(3).Control(4)=   "Label19(4)"
            Tab(3).Control(4).Enabled=   0   'False
            Tab(3).Control(5)=   "lstCutRate(0)"
            Tab(3).Control(5).Enabled=   0   'False
            Tab(3).Control(6)=   "lstHCIntensity(2)"
            Tab(3).Control(6).Enabled=   0   'False
            Tab(3).Control(7)=   "lstHCIntensity(3)"
            Tab(3).Control(7).Enabled=   0   'False
            Tab(3).Control(8)=   "lstCutType(0)"
            Tab(3).Control(8).Enabled=   0   'False
            Tab(3).Control(9)=   "txtCutColour"
            Tab(3).Control(9).Enabled=   0   'False
            Tab(3).ControlCount=   10
            TabCaption(4)   =   "Crush Cut"
            Tab(4).ControlEnabled=   0   'False
            Tab(4).Control(0)=   "Label19(5)"
            Tab(4).Control(0).Enabled=   0   'False
            Tab(4).Control(1)=   "Label19(6)"
            Tab(4).Control(1).Enabled=   0   'False
            Tab(4).Control(2)=   "Label19(7)"
            Tab(4).Control(2).Enabled=   0   'False
            Tab(4).Control(3)=   "Label19(8)"
            Tab(4).Control(3).Enabled=   0   'False
            Tab(4).Control(4)=   "Label19(9)"
            Tab(4).Control(4).Enabled=   0   'False
            Tab(4).Control(5)=   "txtCrushCutColour(0)"
            Tab(4).Control(6)=   "lstCutType(1)"
            Tab(4).Control(7)=   "lstHCIntensity(5)"
            Tab(4).Control(8)=   "lstHCIntensity(4)"
            Tab(4).Control(9)=   "lstCutRate(1)"
            Tab(4).ControlCount=   10
            TabCaption(5)   =   "Natural Cut"
            Tab(5).ControlEnabled=   0   'False
            Tab(5).Control(0)=   "Label19(10)"
            Tab(5).Control(0).Enabled=   0   'False
            Tab(5).Control(1)=   "Label19(11)"
            Tab(5).Control(1).Enabled=   0   'False
            Tab(5).Control(2)=   "Label19(12)"
            Tab(5).Control(2).Enabled=   0   'False
            Tab(5).Control(3)=   "lstCutRate(2)"
            Tab(5).Control(4)=   "lstCutType(2)"
            Tab(5).Control(5)=   "txtNaturalCutColour"
            Tab(5).Control(6)=   "Frame16"
            Tab(5).Control(6).Enabled=   0   'False
            Tab(5).ControlCount=   7
            TabCaption(6)   =   "Natural Crush Cut"
            Tab(6).ControlEnabled=   0   'False
            Tab(6).Control(0)=   "Label19(13)"
            Tab(6).Control(0).Enabled=   0   'False
            Tab(6).Control(1)=   "Label19(14)"
            Tab(6).Control(1).Enabled=   0   'False
            Tab(6).Control(2)=   "Label19(15)"
            Tab(6).Control(2).Enabled=   0   'False
            Tab(6).Control(3)=   "lstCutRate(3)"
            Tab(6).Control(4)=   "lstCutType(3)"
            Tab(6).Control(5)=   "txtNaturalCrushCutColour"
            Tab(6).Control(6)=   "Frame17"
            Tab(6).Control(6).Enabled=   0   'False
            Tab(6).ControlCount=   7
            TabCaption(7)   =   "Residue Fluor"
            Tab(7).ControlEnabled=   0   'False
            Tab(7).Control(0)=   "txtCrushCutColour(1)"
            Tab(7).Control(1)=   "lstHCIntensity(7)"
            Tab(7).Control(2)=   "lstHCIntensity(6)"
            Tab(7).Control(3)=   "lstResidualRing(0)"
            Tab(7).Control(4)=   "Label19(19)"
            Tab(7).Control(4).Enabled=   0   'False
            Tab(7).Control(5)=   "Label19(18)"
            Tab(7).Control(5).Enabled=   0   'False
            Tab(7).Control(6)=   "Label19(17)"
            Tab(7).Control(6).Enabled=   0   'False
            Tab(7).Control(7)=   "Label19(16)"
            Tab(7).Control(7).Enabled=   0   'False
            Tab(7).ControlCount=   8
            TabCaption(8)   =   "Residue Nat."
            Tab(8).ControlEnabled=   0   'False
            Tab(8).Control(0)=   "Label19(20)"
            Tab(8).Control(0).Enabled=   0   'False
            Tab(8).Control(1)=   "Label19(21)"
            Tab(8).Control(1).Enabled=   0   'False
            Tab(8).Control(2)=   "lstResidualRing(1)"
            Tab(8).Control(3)=   "txtCrushCutColour(2)"
            Tab(8).Control(4)=   "Frame18"
            Tab(8).Control(4).Enabled=   0   'False
            Tab(8).ControlCount=   5
            Begin VB.Frame Frame18 
               Caption         =   "Residue -  Natural Light"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1095
               Left            =   -70320
               TabIndex        =   329
               Top             =   480
               Width           =   3975
               Begin VB.Label Label21 
                  BackStyle       =   0  'Transparent
                  Height          =   855
                  Left            =   120
                  TabIndex        =   330
                  Top             =   240
                  Width           =   3735
                  WordWrap        =   -1  'True
               End
            End
            Begin VB.TextBox txtCrushCutColour 
               Height          =   855
               Index           =   2
               Left            =   -72600
               MultiLine       =   -1  'True
               TabIndex        =   326
               Top             =   720
               Width           =   2175
            End
            Begin VB.ListBox lstResidualRing 
               Height          =   840
               Index           =   1
               Left            =   -74880
               TabIndex        =   325
               Top             =   720
               Width           =   2055
            End
            Begin VB.TextBox txtCrushCutColour 
               Height          =   855
               Index           =   1
               Left            =   -69480
               MultiLine       =   -1  'True
               TabIndex        =   320
               Top             =   720
               Width           =   2175
            End
            Begin VB.ListBox lstHCIntensity 
               Height          =   840
               Index           =   7
               Left            =   -71040
               TabIndex        =   319
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstHCIntensity 
               Height          =   840
               Index           =   6
               Left            =   -72720
               TabIndex        =   318
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstResidualRing 
               Height          =   840
               Index           =   0
               Left            =   -74880
               TabIndex        =   317
               Top             =   720
               Width           =   2055
            End
            Begin VB.Frame Frame17 
               Caption         =   "Natural Crush Cut"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1095
               Left            =   -69480
               TabIndex        =   315
               Top             =   480
               Width           =   3135
               Begin VB.Label Label20 
                  BackStyle       =   0  'Transparent
                  Caption         =   "Determine the cut colour, type and rate after applying a solvent to the sample and observe under natural light."
                  Height          =   735
                  Left            =   120
                  TabIndex        =   316
                  Top             =   240
                  Width           =   2895
                  WordWrap        =   -1  'True
               End
            End
            Begin VB.TextBox txtNaturalCrushCutColour 
               Height          =   855
               Left            =   -73320
               MultiLine       =   -1  'True
               TabIndex        =   311
               Top             =   720
               Width           =   2175
            End
            Begin VB.ListBox lstCutType 
               Height          =   840
               Index           =   3
               Left            =   -71040
               TabIndex        =   310
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstCutRate 
               Height          =   840
               Index           =   3
               Left            =   -74880
               TabIndex        =   309
               Top             =   720
               Width           =   1455
            End
            Begin VB.Frame Frame16 
               Caption         =   "Natural Cut"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1095
               Left            =   -69360
               TabIndex        =   307
               Top             =   480
               Width           =   2895
               Begin VB.Label Label5 
                  BackStyle       =   0  'Transparent
                  Height          =   855
                  Left            =   120
                  TabIndex        =   308
                  Top             =   240
                  Width           =   2655
                  WordWrap        =   -1  'True
               End
            End
            Begin VB.TextBox txtNaturalCutColour 
               Height          =   855
               Left            =   -73320
               MultiLine       =   -1  'True
               TabIndex        =   303
               Top             =   720
               Width           =   2175
            End
            Begin VB.ListBox lstCutType 
               Height          =   840
               Index           =   2
               Left            =   -71040
               TabIndex        =   302
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstCutRate 
               Height          =   840
               Index           =   2
               Left            =   -74880
               TabIndex        =   301
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstCutRate 
               Height          =   840
               Index           =   1
               Left            =   -74880
               TabIndex        =   295
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstHCIntensity 
               Height          =   840
               Index           =   4
               Left            =   -73320
               TabIndex        =   294
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstHCIntensity 
               Height          =   840
               Index           =   5
               Left            =   -71760
               TabIndex        =   293
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstCutType 
               Height          =   840
               Index           =   1
               Left            =   -67920
               TabIndex        =   292
               Top             =   720
               Width           =   1455
            End
            Begin VB.TextBox txtCrushCutColour 
               Height          =   855
               Index           =   0
               Left            =   -70200
               MultiLine       =   -1  'True
               TabIndex        =   291
               Top             =   720
               Width           =   2175
            End
            Begin VB.TextBox txtCutColour 
               Height          =   855
               Left            =   4800
               MultiLine       =   -1  'True
               TabIndex        =   267
               Top             =   720
               Width           =   2175
            End
            Begin VB.ListBox lstCutType 
               Height          =   840
               Index           =   0
               Left            =   7080
               TabIndex        =   265
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstHCIntensity 
               Height          =   840
               Index           =   3
               Left            =   3240
               TabIndex        =   262
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstHCIntensity 
               Height          =   840
               Index           =   2
               Left            =   1680
               TabIndex        =   261
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstCutRate 
               Height          =   840
               Index           =   0
               Left            =   120
               TabIndex        =   259
               Top             =   720
               Width           =   1455
            End
            Begin VB.ComboBox cmbHCDistribution 
               Height          =   315
               Left            =   -71400
               TabIndex        =   258
               Text            =   "Combo1"
               Top             =   720
               Width           =   975
            End
            Begin VB.ListBox lstHCDistribution 
               Height          =   1035
               Index           =   1
               Left            =   -67680
               TabIndex        =   255
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstHCDistribution 
               Height          =   1035
               Index           =   0
               Left            =   -69120
               MultiSelect     =   1  'Simple
               TabIndex        =   254
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstHCIntensity 
               Height          =   1035
               Index           =   1
               Left            =   -70560
               TabIndex        =   252
               Top             =   600
               Width           =   1335
            End
            Begin VB.TextBox txtDirectUVColour 
               Height          =   1095
               Left            =   -73800
               MultiLine       =   -1  'True
               TabIndex        =   250
               Top             =   600
               Width           =   1695
            End
            Begin VB.ListBox lstHCIntensity 
               Height          =   1035
               Index           =   0
               Left            =   -72000
               MultiSelect     =   1  'Simple
               TabIndex        =   248
               Top             =   600
               Width           =   1335
            End
            Begin VB.ComboBox cmbFluorPC 
               Height          =   315
               Left            =   -74760
               TabIndex        =   247
               Text            =   "Combo1"
               Top             =   600
               Width           =   855
            End
            Begin VB.ListBox lstOdour 
               Height          =   1035
               Left            =   -74520
               MultiSelect     =   1  'Simple
               TabIndex        =   245
               Top             =   600
               Width           =   1695
            End
            Begin VB.TextBox txtStainColour 
               Height          =   1095
               Left            =   -74400
               TabIndex        =   242
               Text            =   "Text1"
               Top             =   600
               Width           =   2775
            End
            Begin VB.Label Label19 
               Caption         =   "Residual Ring"
               Height          =   255
               Index           =   21
               Left            =   -74880
               TabIndex        =   328
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label19 
               Caption         =   "Residue Colour"
               Height          =   255
               Index           =   20
               Left            =   -72600
               TabIndex        =   327
               Top             =   480
               Width           =   1695
            End
            Begin VB.Label Label19 
               Caption         =   "Residual Ring"
               Height          =   255
               Index           =   19
               Left            =   -74880
               TabIndex        =   324
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label19 
               Caption         =   "Residue Colour"
               Height          =   255
               Index           =   18
               Left            =   -69480
               TabIndex        =   323
               Top             =   480
               Width           =   1695
            End
            Begin VB.Label Label19 
               Caption         =   "Dominant Intensity"
               Height          =   255
               Index           =   17
               Left            =   -71040
               TabIndex        =   322
               Top             =   480
               Width           =   1335
            End
            Begin VB.Label Label19 
               Caption         =   "Intensity Range"
               Height          =   255
               Index           =   16
               Left            =   -72720
               TabIndex        =   321
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Colour"
               Height          =   255
               Index           =   15
               Left            =   -73320
               TabIndex        =   314
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Type"
               Height          =   255
               Index           =   14
               Left            =   -71040
               TabIndex        =   313
               Top             =   480
               Width           =   735
            End
            Begin VB.Label Label19 
               Caption         =   "Cut rate"
               Height          =   255
               Index           =   13
               Left            =   -74880
               TabIndex        =   312
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Colour"
               Height          =   255
               Index           =   12
               Left            =   -73320
               TabIndex        =   306
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Type"
               Height          =   255
               Index           =   11
               Left            =   -71040
               TabIndex        =   305
               Top             =   480
               Width           =   735
            End
            Begin VB.Label Label19 
               Caption         =   "Cut rate"
               Height          =   255
               Index           =   10
               Left            =   -74880
               TabIndex        =   304
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label19 
               Caption         =   "Cut rate"
               Height          =   255
               Index           =   9
               Left            =   -74880
               TabIndex        =   300
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Intensity Range"
               Height          =   255
               Index           =   8
               Left            =   -73320
               TabIndex        =   299
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label19 
               Caption         =   "Dominant Intensity"
               Height          =   255
               Index           =   7
               Left            =   -71760
               TabIndex        =   298
               Top             =   480
               Width           =   1335
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Type"
               Height          =   255
               Index           =   6
               Left            =   -67920
               TabIndex        =   297
               Top             =   480
               Width           =   735
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Colour"
               Height          =   255
               Index           =   5
               Left            =   -70200
               TabIndex        =   296
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Colour"
               Height          =   255
               Index           =   4
               Left            =   4800
               TabIndex        =   268
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Type"
               Height          =   255
               Index           =   3
               Left            =   7080
               TabIndex        =   266
               Top             =   480
               Width           =   735
            End
            Begin VB.Label Label19 
               Caption         =   "Dominant Intensity"
               Height          =   255
               Index           =   2
               Left            =   3240
               TabIndex        =   264
               Top             =   480
               Width           =   1335
            End
            Begin VB.Label Label19 
               Caption         =   "Cut Intensity Range"
               Height          =   255
               Index           =   1
               Left            =   1680
               TabIndex        =   263
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label19 
               Caption         =   "Cut rate"
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   260
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label18 
               Caption         =   "Dominant "
               Height          =   255
               Index           =   7
               Left            =   -67680
               TabIndex        =   257
               Top             =   360
               Width           =   855
            End
            Begin VB.Label Label18 
               Caption         =   "Distribution Range"
               Height          =   255
               Index           =   6
               Left            =   -69120
               TabIndex        =   256
               Top             =   360
               Width           =   1335
            End
            Begin VB.Label Label18 
               Caption         =   "Dominant "
               Height          =   255
               Index           =   5
               Left            =   -70560
               TabIndex        =   253
               Top             =   360
               Width           =   1575
            End
            Begin VB.Label Label18 
               Caption         =   "Intensity Range"
               Height          =   255
               Index           =   4
               Left            =   -72000
               TabIndex        =   251
               Top             =   360
               Width           =   1575
            End
            Begin VB.Label Label18 
               Caption         =   "Colour"
               Height          =   255
               Index           =   3
               Left            =   -73800
               TabIndex        =   249
               Top             =   360
               Width           =   2175
            End
            Begin VB.Label Label18 
               Caption         =   "Odour Intensity"
               Height          =   255
               Index           =   2
               Left            =   -74520
               TabIndex        =   246
               Top             =   360
               Width           =   2175
            End
            Begin VB.Label Label18 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   1
               Left            =   -71400
               TabIndex        =   244
               Top             =   480
               Width           =   2175
            End
            Begin VB.Label Label18 
               Caption         =   "Stain Colour"
               Height          =   255
               Index           =   0
               Left            =   -74400
               TabIndex        =   243
               Top             =   360
               Width           =   2175
            End
         End
         Begin TabDlg.SSTab tabAccessories 
            Height          =   1815
            Left            =   -74880
            TabIndex        =   132
            Top             =   840
            Width           =   8535
            _ExtentX        =   15055
            _ExtentY        =   3201
            _Version        =   327681
            Style           =   1
            Tabs            =   7
            TabsPerRow      =   7
            TabHeight       =   520
            ForeColor       =   8388608
            TabCaption(0)   =   "Accessory 1"
            Tab(0).ControlEnabled=   -1  'True
            Tab(0).Control(0)=   "Label17(0)"
            Tab(0).Control(0).Enabled=   0   'False
            Tab(0).Control(1)=   "Label17(1)"
            Tab(0).Control(1).Enabled=   0   'False
            Tab(0).Control(2)=   "Label17(2)"
            Tab(0).Control(2).Enabled=   0   'False
            Tab(0).Control(3)=   "lstAccessory(0)"
            Tab(0).Control(3).Enabled=   0   'False
            Tab(0).Control(4)=   "cmbDistribution(0)"
            Tab(0).Control(4).Enabled=   0   'False
            Tab(0).Control(5)=   "lstOccurance(0)"
            Tab(0).Control(5).Enabled=   0   'False
            Tab(0).ControlCount=   6
            TabCaption(1)   =   "Accessory 2"
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "Label17(3)"
            Tab(1).Control(0).Enabled=   0   'False
            Tab(1).Control(1)=   "Label17(4)"
            Tab(1).Control(1).Enabled=   0   'False
            Tab(1).Control(2)=   "Label17(5)"
            Tab(1).Control(2).Enabled=   0   'False
            Tab(1).Control(3)=   "lstAccessory(1)"
            Tab(1).Control(4)=   "cmbDistribution(1)"
            Tab(1).Control(5)=   "lstOccurance(1)"
            Tab(1).ControlCount=   6
            TabCaption(2)   =   "Accessory 3"
            Tab(2).ControlEnabled=   0   'False
            Tab(2).Control(0)=   "Label17(6)"
            Tab(2).Control(0).Enabled=   0   'False
            Tab(2).Control(1)=   "Label17(7)"
            Tab(2).Control(1).Enabled=   0   'False
            Tab(2).Control(2)=   "Label17(8)"
            Tab(2).Control(2).Enabled=   0   'False
            Tab(2).Control(3)=   "lstAccessory(2)"
            Tab(2).Control(4)=   "cmbDistribution(2)"
            Tab(2).Control(5)=   "lstOccurance(2)"
            Tab(2).ControlCount=   6
            TabCaption(3)   =   "Accessory 4"
            Tab(3).ControlEnabled=   0   'False
            Tab(3).Control(0)=   "Label17(9)"
            Tab(3).Control(0).Enabled=   0   'False
            Tab(3).Control(1)=   "Label17(10)"
            Tab(3).Control(1).Enabled=   0   'False
            Tab(3).Control(2)=   "Label17(11)"
            Tab(3).Control(2).Enabled=   0   'False
            Tab(3).Control(3)=   "lstAccessory(3)"
            Tab(3).Control(4)=   "cmbDistribution(3)"
            Tab(3).Control(5)=   "lstOccurance(3)"
            Tab(3).ControlCount=   6
            TabCaption(4)   =   "Accessory 5"
            Tab(4).ControlEnabled=   0   'False
            Tab(4).Control(0)=   "Label17(12)"
            Tab(4).Control(0).Enabled=   0   'False
            Tab(4).Control(1)=   "Label17(13)"
            Tab(4).Control(1).Enabled=   0   'False
            Tab(4).Control(2)=   "Label17(14)"
            Tab(4).Control(2).Enabled=   0   'False
            Tab(4).Control(3)=   "lstAccessory(4)"
            Tab(4).Control(4)=   "cmbDistribution(4)"
            Tab(4).Control(5)=   "lstOccurance(4)"
            Tab(4).ControlCount=   6
            TabCaption(5)   =   "Accessory 6"
            Tab(5).ControlEnabled=   0   'False
            Tab(5).Control(0)=   "Label17(15)"
            Tab(5).Control(0).Enabled=   0   'False
            Tab(5).Control(1)=   "Label17(16)"
            Tab(5).Control(1).Enabled=   0   'False
            Tab(5).Control(2)=   "Label17(17)"
            Tab(5).Control(2).Enabled=   0   'False
            Tab(5).Control(3)=   "lstAccessory(5)"
            Tab(5).Control(4)=   "cmbDistribution(5)"
            Tab(5).Control(5)=   "lstOccurance(5)"
            Tab(5).ControlCount=   6
            TabCaption(6)   =   "Accessory 7"
            Tab(6).ControlEnabled=   0   'False
            Tab(6).Control(0)=   "Label17(18)"
            Tab(6).Control(0).Enabled=   0   'False
            Tab(6).Control(1)=   "Label17(19)"
            Tab(6).Control(1).Enabled=   0   'False
            Tab(6).Control(2)=   "Label17(20)"
            Tab(6).Control(2).Enabled=   0   'False
            Tab(6).Control(3)=   "lstAccessory(6)"
            Tab(6).Control(4)=   "cmbDistribution(6)"
            Tab(6).Control(5)=   "lstOccurance(6)"
            Tab(6).ControlCount=   6
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   6
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   172
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   6
               Left            =   -74400
               TabIndex        =   171
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   6
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   169
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   5
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   166
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   5
               Left            =   -74400
               TabIndex        =   165
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   5
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   163
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   4
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   160
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   4
               Left            =   -74400
               TabIndex        =   159
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   4
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   157
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   3
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   154
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   3
               Left            =   -74400
               TabIndex        =   153
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   3
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   151
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   2
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   148
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   2
               Left            =   -74400
               TabIndex        =   147
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   2
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   145
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   1
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   142
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   1
               Left            =   -74400
               TabIndex        =   141
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   1
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   139
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   0
               Left            =   5760
               Sorted          =   -1  'True
               TabIndex        =   136
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   0
               Left            =   600
               TabIndex        =   135
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   0
               Left            =   2640
               Sorted          =   -1  'True
               TabIndex        =   133
               Top             =   600
               Width           =   2415
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   20
               Left            =   -69240
               TabIndex        =   174
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   19
               Left            =   -74400
               TabIndex        =   173
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   18
               Left            =   -72360
               TabIndex        =   170
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   17
               Left            =   -69240
               TabIndex        =   168
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   16
               Left            =   -74400
               TabIndex        =   167
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   15
               Left            =   -72360
               TabIndex        =   164
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   14
               Left            =   -69240
               TabIndex        =   162
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   13
               Left            =   -74400
               TabIndex        =   161
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   12
               Left            =   -72360
               TabIndex        =   158
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   11
               Left            =   -69240
               TabIndex        =   156
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   10
               Left            =   -74400
               TabIndex        =   155
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   9
               Left            =   -72360
               TabIndex        =   152
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   8
               Left            =   -69240
               TabIndex        =   150
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   7
               Left            =   -74400
               TabIndex        =   149
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   6
               Left            =   -72360
               TabIndex        =   146
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   5
               Left            =   -69240
               TabIndex        =   144
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   4
               Left            =   -74400
               TabIndex        =   143
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   3
               Left            =   -72360
               TabIndex        =   140
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   2
               Left            =   5760
               TabIndex        =   138
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   1
               Left            =   600
               TabIndex        =   137
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   0
               Left            =   2640
               TabIndex        =   134
               Top             =   360
               Width           =   1815
            End
         End
         Begin TabDlg.SSTab tabCements 
            Height          =   1815
            Left            =   -74760
            TabIndex        =   109
            Top             =   720
            Width           =   8535
            _ExtentX        =   15055
            _ExtentY        =   3201
            _Version        =   327681
            Style           =   1
            TabHeight       =   520
            ForeColor       =   8388608
            TabCaption(0)   =   "Cement Type 1"
            Tab(0).ControlEnabled=   -1  'True
            Tab(0).Control(0)=   "Label16(0)"
            Tab(0).Control(0).Enabled=   0   'False
            Tab(0).Control(1)=   "Label16(1)"
            Tab(0).Control(1).Enabled=   0   'False
            Tab(0).Control(2)=   "Label16(2)"
            Tab(0).Control(2).Enabled=   0   'False
            Tab(0).Control(3)=   "cmbCementPC(0)"
            Tab(0).Control(3).Enabled=   0   'False
            Tab(0).Control(4)=   "lstCements(0)"
            Tab(0).Control(4).Enabled=   0   'False
            Tab(0).Control(5)=   "lstDegree(1)"
            Tab(0).Control(5).Enabled=   0   'False
            Tab(0).Control(6)=   "lstDegree(0)"
            Tab(0).Control(6).Enabled=   0   'False
            Tab(0).ControlCount=   7
            TabCaption(1)   =   "Cement Type 2"
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "Label16(3)"
            Tab(1).Control(0).Enabled=   0   'False
            Tab(1).Control(1)=   "Label16(5)"
            Tab(1).Control(1).Enabled=   0   'False
            Tab(1).Control(2)=   "Label16(7)"
            Tab(1).Control(2).Enabled=   0   'False
            Tab(1).Control(3)=   "cmbCementPC(1)"
            Tab(1).Control(4)=   "lstCements(1)"
            Tab(1).Control(5)=   "lstDegree(2)"
            Tab(1).Control(6)=   "lstDegree(3)"
            Tab(1).ControlCount=   7
            TabCaption(2)   =   "Cement Type 3"
            Tab(2).ControlEnabled=   0   'False
            Tab(2).Control(0)=   "Label16(4)"
            Tab(2).Control(0).Enabled=   0   'False
            Tab(2).Control(1)=   "Label16(6)"
            Tab(2).Control(1).Enabled=   0   'False
            Tab(2).Control(2)=   "Label16(8)"
            Tab(2).Control(2).Enabled=   0   'False
            Tab(2).Control(3)=   "cmbCementPC(2)"
            Tab(2).Control(4)=   "lstCements(2)"
            Tab(2).Control(5)=   "lstDegree(4)"
            Tab(2).Control(6)=   "lstDegree(5)"
            Tab(2).ControlCount=   7
            Begin VB.ListBox lstDegree 
               Height          =   1035
               Index           =   5
               Left            =   -68520
               TabIndex        =   124
               Top             =   720
               Width           =   1815
            End
            Begin VB.ListBox lstDegree 
               Height          =   1035
               Index           =   4
               Left            =   -70680
               MultiSelect     =   1  'Simple
               TabIndex        =   123
               Top             =   720
               Width           =   1815
            End
            Begin VB.ListBox lstCements 
               Height          =   1035
               Index           =   2
               Left            =   -72840
               Sorted          =   -1  'True
               TabIndex        =   122
               Top             =   720
               Width           =   1815
            End
            Begin VB.ComboBox cmbCementPC 
               Height          =   315
               Index           =   2
               Left            =   -74640
               TabIndex        =   121
               Text            =   "cmbCementPC"
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstDegree 
               Height          =   1035
               Index           =   3
               Left            =   -68520
               TabIndex        =   120
               Top             =   720
               Width           =   1815
            End
            Begin VB.ListBox lstDegree 
               Height          =   1035
               Index           =   2
               Left            =   -70680
               MultiSelect     =   1  'Simple
               TabIndex        =   119
               Top             =   720
               Width           =   1815
            End
            Begin VB.ListBox lstCements 
               Height          =   1035
               Index           =   1
               Left            =   -72840
               Sorted          =   -1  'True
               TabIndex        =   118
               Top             =   720
               Width           =   1815
            End
            Begin VB.ComboBox cmbCementPC 
               Height          =   315
               Index           =   1
               Left            =   -74640
               TabIndex        =   117
               Text            =   "cmbCementPC"
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstDegree 
               Height          =   1035
               Index           =   0
               Left            =   6480
               TabIndex        =   115
               Top             =   720
               Width           =   1815
            End
            Begin VB.ListBox lstDegree 
               Height          =   1035
               Index           =   1
               Left            =   4320
               MultiSelect     =   1  'Simple
               TabIndex        =   112
               Top             =   720
               Width           =   1815
            End
            Begin VB.ListBox lstCements 
               Height          =   1035
               Index           =   0
               Left            =   2160
               Sorted          =   -1  'True
               TabIndex        =   111
               Top             =   720
               Width           =   1815
            End
            Begin VB.ComboBox cmbCementPC 
               Height          =   315
               Index           =   0
               Left            =   360
               TabIndex        =   110
               Text            =   "cmbCementPC"
               Top             =   720
               Width           =   1455
            End
            Begin VB.Label Label16 
               Caption         =   "Dominant"
               Height          =   255
               Index           =   8
               Left            =   -68520
               TabIndex        =   130
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label16 
               Caption         =   "Dominant"
               Height          =   255
               Index           =   7
               Left            =   -68520
               TabIndex        =   129
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label16 
               Caption         =   "Degree range"
               Height          =   255
               Index           =   6
               Left            =   -70680
               TabIndex        =   128
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label16 
               Caption         =   "Degree range"
               Height          =   255
               Index           =   5
               Left            =   -70680
               TabIndex        =   127
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label16 
               Caption         =   "Cement Type"
               Height          =   255
               Index           =   4
               Left            =   -72840
               TabIndex        =   126
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label16 
               Caption         =   "Cement Type"
               Height          =   255
               Index           =   3
               Left            =   -72840
               TabIndex        =   125
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label16 
               Caption         =   "Dominant"
               Height          =   255
               Index           =   2
               Left            =   6480
               TabIndex        =   116
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label16 
               Caption         =   "Degree range"
               Height          =   255
               Index           =   1
               Left            =   4320
               TabIndex        =   114
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label16 
               Caption         =   "Cement Type"
               Height          =   255
               Index           =   0
               Left            =   2160
               TabIndex        =   113
               Top             =   480
               Width           =   1455
            End
         End
         Begin VB.Frame Frame14 
            Caption         =   "Observations / Colour"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1455
            Left            =   -69840
            TabIndex        =   106
            Top             =   1080
            Width           =   3615
            Begin VB.TextBox txtMatrix 
               Height          =   735
               Left            =   240
               MultiLine       =   -1  'True
               ScrollBars      =   2  'Vertical
               TabIndex        =   107
               Top             =   480
               Width           =   3135
            End
         End
         Begin VB.Frame Frame11 
            Caption         =   "Matrix Composition"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1455
            Left            =   -74640
            TabIndex        =   98
            Top             =   1080
            Width           =   4575
            Begin VB.TextBox txtCalcSilt 
               BackColor       =   &H00C0C0C0&
               Enabled         =   0   'False
               Height          =   285
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   108
               Top             =   480
               Width           =   975
            End
            Begin VB.TextBox txtSilicaSilt 
               BackColor       =   &H00C0C0C0&
               Enabled         =   0   'False
               Height          =   285
               Left            =   3240
               Locked          =   -1  'True
               TabIndex        =   105
               Top             =   960
               Width           =   975
            End
            Begin VB.TextBox txtSilicaClay 
               BackColor       =   &H00C0C0C0&
               Enabled         =   0   'False
               Height          =   285
               Left            =   1800
               Locked          =   -1  'True
               TabIndex        =   101
               Top             =   960
               Width           =   855
            End
            Begin VB.TextBox txtCalcClay 
               BackColor       =   &H00C0C0C0&
               Height          =   285
               Left            =   1800
               Locked          =   -1  'True
               TabIndex        =   99
               Top             =   480
               Width           =   855
            End
            Begin VB.Label Label15 
               Caption         =   "Silt Size"
               Height          =   255
               Index           =   3
               Left            =   3240
               TabIndex        =   104
               Top             =   240
               Width           =   855
            End
            Begin VB.Label Label15 
               Caption         =   "Clay Size"
               Height          =   255
               Index           =   2
               Left            =   1800
               TabIndex        =   103
               Top             =   240
               Width           =   1335
            End
            Begin VB.Label Label15 
               Caption         =   "Siliciclastic Matrix %"
               Height          =   255
               Index           =   1
               Left            =   120
               TabIndex        =   102
               Top             =   960
               Width           =   1695
            End
            Begin VB.Label Label15 
               Caption         =   "Calcareous Matrix %"
               Height          =   255
               Index           =   0
               Left            =   120
               TabIndex        =   100
               Top             =   480
               Width           =   1695
            End
         End
         Begin VB.Frame Frame10 
            Caption         =   "Frame10"
            Height          =   1575
            Left            =   -68280
            TabIndex        =   95
            Top             =   960
            Width           =   2175
         End
         Begin VB.ListBox lstPorosity 
            Height          =   1425
            Index           =   1
            Left            =   -69960
            TabIndex        =   94
            Top             =   1080
            Width           =   1455
         End
         Begin VB.ListBox lstPorosity 
            Height          =   1425
            Index           =   0
            Left            =   -71640
            MultiSelect     =   1  'Simple
            TabIndex        =   93
            Top             =   1080
            Width           =   1455
         End
         Begin VB.ListBox lstSiliciclastic 
            Height          =   1425
            Left            =   -73440
            TabIndex        =   92
            Top             =   1080
            Width           =   1455
         End
         Begin VB.Frame Frame7 
            Caption         =   "Lithology"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1575
            Left            =   -74880
            TabIndex        =   89
            Top             =   960
            Width           =   1335
            Begin VB.OptionButton optLithology 
               Caption         =   "Carbonate"
               Height          =   255
               Index           =   1
               Left            =   120
               Style           =   1  'Graphical
               TabIndex        =   91
               Top             =   960
               Width           =   1095
            End
            Begin VB.OptionButton optLithology 
               Caption         =   "Siliciclastic"
               Height          =   255
               Index           =   0
               Left            =   120
               Style           =   1  'Graphical
               TabIndex        =   90
               Top             =   360
               Value           =   -1  'True
               Width           =   1095
            End
         End
         Begin VB.ListBox lstCarbonate 
            Height          =   1425
            Left            =   -73440
            TabIndex        =   87
            Top             =   1080
            Width           =   1455
         End
         Begin VB.ListBox lstFracture 
            Height          =   1425
            Index           =   1
            Left            =   -72600
            TabIndex        =   75
            Top             =   1080
            Width           =   1455
         End
         Begin VB.ListBox lstFracture 
            Height          =   1425
            Index           =   0
            Left            =   -74400
            MultiSelect     =   1  'Simple
            TabIndex        =   74
            Top             =   1080
            Width           =   1455
         End
         Begin VB.ListBox lstHardness 
            Height          =   1425
            Index           =   1
            Left            =   -72600
            TabIndex        =   73
            Top             =   1080
            Width           =   1455
         End
         Begin VB.ListBox lstHardness 
            Height          =   1425
            Index           =   0
            Left            =   -74400
            MultiSelect     =   1  'Simple
            TabIndex        =   72
            Top             =   1080
            Width           =   1455
         End
         Begin TabDlg.SSTab tabTexture 
            Height          =   1935
            Left            =   -74880
            TabIndex        =   17
            Top             =   720
            Width           =   8775
            _ExtentX        =   15478
            _ExtentY        =   3413
            _Version        =   327681
            Style           =   1
            Tabs            =   7
            TabsPerRow      =   7
            TabHeight       =   520
            BackColor       =   12632256
            ForeColor       =   8388608
            TabCaption(0)   =   "Composition"
            Tab(0).ControlEnabled=   -1  'True
            Tab(0).Control(0)=   "Label9(0)"
            Tab(0).Control(0).Enabled=   0   'False
            Tab(0).Control(1)=   "Label9(1)"
            Tab(0).Control(1).Enabled=   0   'False
            Tab(0).Control(2)=   "Label9(2)"
            Tab(0).Control(2).Enabled=   0   'False
            Tab(0).Control(3)=   "Label9(3)"
            Tab(0).Control(3).Enabled=   0   'False
            Tab(0).Control(4)=   "Label9(4)"
            Tab(0).Control(4).Enabled=   0   'False
            Tab(0).Control(5)=   "Label9(5)"
            Tab(0).Control(5).Enabled=   0   'False
            Tab(0).Control(6)=   "Label9(6)"
            Tab(0).Control(6).Enabled=   0   'False
            Tab(0).Control(7)=   "Label9(7)"
            Tab(0).Control(7).Enabled=   0   'False
            Tab(0).Control(8)=   "Shape2"
            Tab(0).Control(8).Enabled=   0   'False
            Tab(0).Control(9)=   "Line1"
            Tab(0).Control(9).Enabled=   0   'False
            Tab(0).Control(10)=   "Line2"
            Tab(0).Control(10).Enabled=   0   'False
            Tab(0).Control(11)=   "Line3"
            Tab(0).Control(11).Enabled=   0   'False
            Tab(0).Control(12)=   "Shape3"
            Tab(0).Control(12).Enabled=   0   'False
            Tab(0).Control(13)=   "Line4"
            Tab(0).Control(13).Enabled=   0   'False
            Tab(0).Control(14)=   "Line5"
            Tab(0).Control(14).Enabled=   0   'False
            Tab(0).Control(15)=   "Line6"
            Tab(0).Control(15).Enabled=   0   'False
            Tab(0).Control(16)=   "Label9(8)"
            Tab(0).Control(16).Enabled=   0   'False
            Tab(0).Control(17)=   "txtCompPC(0)"
            Tab(0).Control(17).Enabled=   0   'False
            Tab(0).Control(18)=   "txtCompPC(1)"
            Tab(0).Control(18).Enabled=   0   'False
            Tab(0).Control(19)=   "txtCompPC(2)"
            Tab(0).Control(19).Enabled=   0   'False
            Tab(0).Control(20)=   "txtCompPC(4)"
            Tab(0).Control(20).Enabled=   0   'False
            Tab(0).Control(21)=   "txtCompPC(5)"
            Tab(0).Control(21).Enabled=   0   'False
            Tab(0).Control(22)=   "txtCompPCTotal"
            Tab(0).Control(22).Enabled=   0   'False
            Tab(0).Control(23)=   "txtCompPC(3)"
            Tab(0).Control(23).Enabled=   0   'False
            Tab(0).ControlCount=   24
            TabCaption(1)   =   "Grain size"
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "txtGrainSizeTotal"
            Tab(1).Control(1)=   "txtGrainSize(7)"
            Tab(1).Control(2)=   "txtGrainSize(6)"
            Tab(1).Control(3)=   "txtGrainSize(5)"
            Tab(1).Control(4)=   "txtGrainSize(4)"
            Tab(1).Control(5)=   "txtGrainSize(3)"
            Tab(1).Control(6)=   "txtGrainSize(2)"
            Tab(1).Control(7)=   "txtGrainSize(1)"
            Tab(1).Control(8)=   "txtGrainSize(0)"
            Tab(1).Control(9)=   "Label11"
            Tab(1).Control(9).Enabled=   0   'False
            Tab(1).Control(10)=   "Label10"
            Tab(1).Control(10).Enabled=   0   'False
            Tab(1).Control(11)=   "Line13"
            Tab(1).Control(11).Enabled=   0   'False
            Tab(1).Control(12)=   "Line12"
            Tab(1).Control(12).Enabled=   0   'False
            Tab(1).Control(13)=   "Line11"
            Tab(1).Control(13).Enabled=   0   'False
            Tab(1).Control(14)=   "Line10"
            Tab(1).Control(14).Enabled=   0   'False
            Tab(1).Control(15)=   "Line9"
            Tab(1).Control(15).Enabled=   0   'False
            Tab(1).Control(16)=   "Line8"
            Tab(1).Control(16).Enabled=   0   'False
            Tab(1).Control(17)=   "Line7"
            Tab(1).Control(17).Enabled=   0   'False
            Tab(1).Control(18)=   "Shape1"
            Tab(1).Control(18).Enabled=   0   'False
            Tab(1).Control(19)=   "Label4(7)"
            Tab(1).Control(19).Enabled=   0   'False
            Tab(1).Control(20)=   "Label4(6)"
            Tab(1).Control(20).Enabled=   0   'False
            Tab(1).Control(21)=   "Label4(5)"
            Tab(1).Control(21).Enabled=   0   'False
            Tab(1).Control(22)=   "Label4(4)"
            Tab(1).Control(22).Enabled=   0   'False
            Tab(1).Control(23)=   "Label4(3)"
            Tab(1).Control(23).Enabled=   0   'False
            Tab(1).Control(24)=   "Label4(2)"
            Tab(1).Control(24).Enabled=   0   'False
            Tab(1).Control(25)=   "Label4(1)"
            Tab(1).Control(25).Enabled=   0   'False
            Tab(1).Control(26)=   "Label4(0)"
            Tab(1).Control(26).Enabled=   0   'False
            Tab(1).ControlCount=   27
            TabCaption(2)   =   "Crystal Size"
            Tab(2).ControlEnabled=   0   'False
            Tab(2).Control(0)=   "Label12(0)"
            Tab(2).Control(0).Enabled=   0   'False
            Tab(2).Control(1)=   "Label12(1)"
            Tab(2).Control(1).Enabled=   0   'False
            Tab(2).Control(2)=   "Frame2"
            Tab(2).Control(2).Enabled=   0   'False
            Tab(2).Control(3)=   "lstCrystalSize(0)"
            Tab(2).Control(4)=   "lstCrystalSize(1)"
            Tab(2).ControlCount=   5
            TabCaption(3)   =   "Roundness"
            Tab(3).ControlEnabled=   0   'False
            Tab(3).Control(0)=   "Label13(0)"
            Tab(3).Control(0).Enabled=   0   'False
            Tab(3).Control(1)=   "Label13(1)"
            Tab(3).Control(1).Enabled=   0   'False
            Tab(3).Control(2)=   "Frame8"
            Tab(3).Control(2).Enabled=   0   'False
            Tab(3).Control(3)=   "lstRoundness(0)"
            Tab(3).Control(4)=   "lstRoundness(1)"
            Tab(3).ControlCount=   5
            TabCaption(4)   =   "Sorting"
            Tab(4).ControlEnabled=   0   'False
            Tab(4).Control(0)=   "Range(0)"
            Tab(4).Control(0).Enabled=   0   'False
            Tab(4).Control(1)=   "Range(1)"
            Tab(4).Control(1).Enabled=   0   'False
            Tab(4).Control(2)=   "Frame9"
            Tab(4).Control(2).Enabled=   0   'False
            Tab(4).Control(3)=   "lstSorting(0)"
            Tab(4).Control(4)=   "lstSorting(1)"
            Tab(4).ControlCount=   5
            TabCaption(5)   =   "Grain Surface"
            Tab(5).ControlEnabled=   0   'False
            Tab(5).Control(0)=   "Range(4)"
            Tab(5).Control(0).Enabled=   0   'False
            Tab(5).Control(1)=   "Range(5)"
            Tab(5).Control(1).Enabled=   0   'False
            Tab(5).Control(2)=   "Frame12"
            Tab(5).Control(2).Enabled=   0   'False
            Tab(5).Control(3)=   "lstGrainSurface(0)"
            Tab(5).Control(4)=   "lstGrainSurface(1)"
            Tab(5).ControlCount=   5
            TabCaption(6)   =   "Crystal Shape"
            Tab(6).ControlEnabled=   0   'False
            Tab(6).Control(0)=   "Range(7)"
            Tab(6).Control(0).Enabled=   0   'False
            Tab(6).Control(1)=   "Range(8)"
            Tab(6).Control(1).Enabled=   0   'False
            Tab(6).Control(2)=   "Frame13"
            Tab(6).Control(2).Enabled=   0   'False
            Tab(6).Control(3)=   "lstCrystalShape(0)"
            Tab(6).Control(4)=   "lstCrystalShape(1)"
            Tab(6).ControlCount=   5
            Begin VB.ListBox lstCrystalShape 
               Height          =   1035
               Index           =   1
               Left            =   -72480
               TabIndex        =   85
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstCrystalShape 
               Height          =   1035
               Index           =   0
               Left            =   -74400
               MultiSelect     =   1  'Simple
               TabIndex        =   84
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstGrainSurface 
               Height          =   1035
               Index           =   1
               Left            =   -72480
               TabIndex        =   83
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstGrainSurface 
               Height          =   1035
               Index           =   0
               Left            =   -74400
               MultiSelect     =   1  'Simple
               TabIndex        =   82
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstSorting 
               Height          =   1035
               Index           =   1
               Left            =   -72480
               TabIndex        =   81
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstSorting 
               Height          =   1035
               Index           =   0
               Left            =   -74400
               MultiSelect     =   1  'Simple
               TabIndex        =   80
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstRoundness 
               Height          =   1035
               Index           =   1
               Left            =   -72480
               TabIndex        =   79
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstRoundness 
               Height          =   1035
               Index           =   0
               Left            =   -74400
               MultiSelect     =   1  'Simple
               TabIndex        =   78
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstCrystalSize 
               Height          =   1035
               Index           =   1
               Left            =   -72480
               TabIndex        =   77
               Top             =   720
               Width           =   1455
            End
            Begin VB.ListBox lstCrystalSize 
               Height          =   1035
               Index           =   0
               Left            =   -74400
               MultiSelect     =   1  'Simple
               TabIndex        =   76
               Top             =   720
               Width           =   1455
            End
            Begin VB.Frame Frame13 
               Caption         =   "Frame13"
               Height          =   1215
               Left            =   -70200
               TabIndex        =   66
               Top             =   600
               Width           =   3735
            End
            Begin VB.Frame Frame12 
               Caption         =   "Frame12"
               Height          =   1215
               Left            =   -70200
               TabIndex        =   65
               Top             =   600
               Width           =   3735
            End
            Begin VB.TextBox txtCompPC 
               Alignment       =   2  'Center
               Height          =   315
               Index           =   3
               Left            =   3840
               TabIndex        =   59
               Top             =   1200
               Width           =   735
            End
            Begin VB.Frame Frame9 
               Caption         =   "Frame9"
               Height          =   1215
               Left            =   -70200
               TabIndex        =   58
               Top             =   600
               Width           =   3855
            End
            Begin VB.Frame Frame8 
               Height          =   1215
               Left            =   -70200
               TabIndex        =   57
               Top             =   600
               Width           =   3855
               Begin VB.Label Label8 
                  Height          =   855
                  Left            =   120
                  TabIndex        =   86
                  Top             =   240
                  Width           =   3375
                  WordWrap        =   -1  'True
               End
            End
            Begin VB.Frame Frame2 
               Caption         =   "Frame2"
               Height          =   1215
               Left            =   -70080
               TabIndex        =   54
               Top             =   600
               Width           =   3735
            End
            Begin VB.TextBox txtGrainSizeTotal 
               Alignment       =   2  'Center
               BackColor       =   &H00C0C0C0&
               Height          =   315
               Left            =   -67800
               Locked          =   -1  'True
               MultiLine       =   -1  'True
               TabIndex        =   50
               Top             =   1440
               Width           =   975
            End
            Begin VB.TextBox txtGrainSize 
               Height          =   285
               Index           =   7
               Left            =   -67680
               TabIndex        =   48
               Top             =   840
               Width           =   735
            End
            Begin VB.TextBox txtGrainSize 
               Height          =   285
               Index           =   6
               Left            =   -68640
               TabIndex        =   47
               Top             =   840
               Width           =   735
            End
            Begin VB.TextBox txtGrainSize 
               Height          =   285
               Index           =   5
               Left            =   -69600
               TabIndex        =   46
               Top             =   840
               Width           =   735
            End
            Begin VB.TextBox txtGrainSize 
               Height          =   285
               Index           =   4
               Left            =   -70560
               TabIndex        =   45
               Top             =   840
               Width           =   735
            End
            Begin VB.TextBox txtGrainSize 
               Height          =   285
               Index           =   3
               Left            =   -71520
               TabIndex        =   44
               Top             =   840
               Width           =   735
            End
            Begin VB.TextBox txtGrainSize 
               Height          =   285
               Index           =   2
               Left            =   -72480
               TabIndex        =   43
               Top             =   840
               Width           =   735
            End
            Begin VB.TextBox txtGrainSize 
               Height          =   285
               Index           =   1
               Left            =   -73440
               TabIndex        =   42
               Top             =   840
               Width           =   735
            End
            Begin VB.TextBox txtGrainSize 
               Height          =   285
               Index           =   0
               Left            =   -74400
               TabIndex        =   41
               Top             =   840
               Width           =   735
            End
            Begin VB.TextBox txtCompPCTotal 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00C0C0C0&
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00000000&
               Height          =   375
               Left            =   6960
               MaxLength       =   3
               MultiLine       =   -1  'True
               TabIndex        =   31
               Top             =   1200
               Width           =   855
            End
            Begin VB.TextBox txtCompPC 
               Alignment       =   2  'Center
               Height          =   315
               Index           =   5
               Left            =   5760
               TabIndex        =   30
               Top             =   1200
               Width           =   735
            End
            Begin VB.TextBox txtCompPC 
               Alignment       =   2  'Center
               Height          =   315
               Index           =   4
               Left            =   4800
               TabIndex        =   29
               Top             =   1200
               Width           =   735
            End
            Begin VB.TextBox txtCompPC 
               Height          =   315
               Index           =   2
               Left            =   2760
               TabIndex        =   28
               Top             =   1200
               Width           =   735
            End
            Begin VB.TextBox txtCompPC 
               Alignment       =   2  'Center
               Height          =   315
               Index           =   1
               Left            =   1800
               TabIndex        =   27
               Top             =   1200
               Width           =   735
            End
            Begin VB.TextBox txtCompPC 
               Alignment       =   1  'Right Justify
               Height          =   315
               Index           =   0
               Left            =   840
               TabIndex        =   26
               Top             =   1200
               Width           =   735
            End
            Begin VB.Label Range 
               Caption         =   "Range From / To"
               Height          =   255
               Index           =   8
               Left            =   -74400
               TabIndex        =   70
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Range 
               Caption         =   "Dominant"
               Height          =   255
               Index           =   7
               Left            =   -72480
               TabIndex        =   69
               Top             =   480
               Width           =   1215
            End
            Begin VB.Label Range 
               Caption         =   "Range From / To"
               Height          =   255
               Index           =   5
               Left            =   -74400
               TabIndex        =   68
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Range 
               Caption         =   "Dominant"
               Height          =   255
               Index           =   4
               Left            =   -72480
               TabIndex        =   67
               Top             =   480
               Width           =   1215
            End
            Begin VB.Label Range 
               Caption         =   "Dominant"
               Height          =   255
               Index           =   1
               Left            =   -72480
               TabIndex        =   61
               Top             =   480
               Width           =   1215
            End
            Begin VB.Label Range 
               Caption         =   "Range From / To"
               Height          =   255
               Index           =   0
               Left            =   -74400
               TabIndex        =   60
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label13 
               Caption         =   "Dominant"
               Height          =   255
               Index           =   1
               Left            =   -72480
               TabIndex        =   56
               Top             =   480
               Width           =   1095
            End
            Begin VB.Label Label13 
               Caption         =   "Range From / To"
               Height          =   255
               Index           =   0
               Left            =   -74400
               TabIndex        =   55
               Top             =   480
               Width           =   1455
            End
            Begin VB.Label Label12 
               Caption         =   "Dominant"
               Height          =   255
               Index           =   1
               Left            =   -72480
               TabIndex        =   53
               Top             =   480
               Width           =   1095
            End
            Begin VB.Label Label12 
               Caption         =   "Range From / To"
               Height          =   255
               Index           =   0
               Left            =   -74400
               TabIndex        =   52
               Top             =   480
               Width           =   1335
            End
            Begin VB.Label Label11 
               Alignment       =   1  'Right Justify
               Caption         =   "Total"
               Height          =   255
               Left            =   -69240
               TabIndex        =   51
               Top             =   1560
               Width           =   1335
            End
            Begin VB.Label Label10 
               Caption         =   "Enter % for each grainsize present.  Must not exceed 100%."
               Height          =   255
               Left            =   -74520
               TabIndex        =   49
               Top             =   1440
               Width           =   4335
            End
            Begin VB.Line Line13 
               X1              =   -67800
               X2              =   -67800
               Y1              =   720
               Y2              =   1320
            End
            Begin VB.Line Line12 
               X1              =   -68760
               X2              =   -68760
               Y1              =   720
               Y2              =   1320
            End
            Begin VB.Line Line11 
               X1              =   -69720
               X2              =   -69720
               Y1              =   720
               Y2              =   1320
            End
            Begin VB.Line Line10 
               X1              =   -70680
               X2              =   -70680
               Y1              =   720
               Y2              =   1320
            End
            Begin VB.Line Line9 
               X1              =   -71640
               X2              =   -71640
               Y1              =   720
               Y2              =   1320
            End
            Begin VB.Line Line8 
               X1              =   -72600
               X2              =   -72600
               Y1              =   720
               Y2              =   1320
            End
            Begin VB.Line Line7 
               X1              =   -73560
               X2              =   -73560
               Y1              =   720
               Y2              =   1320
            End
            Begin VB.Shape Shape1 
               Height          =   615
               Left            =   -74520
               Top             =   720
               Width           =   7695
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Cobble"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   7
               Left            =   -67800
               TabIndex        =   40
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Pebble"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   6
               Left            =   -68760
               TabIndex        =   39
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Granule"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   5
               Left            =   -69720
               TabIndex        =   38
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "V.Coarse"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   4
               Left            =   -70680
               TabIndex        =   37
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Coarse"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   3
               Left            =   -71640
               TabIndex        =   36
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Medium"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   2
               Left            =   -72600
               TabIndex        =   35
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Fine"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   1
               Left            =   -73560
               TabIndex        =   34
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Very Fine"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   0
               Left            =   -74520
               TabIndex        =   33
               Top             =   480
               Width           =   975
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Caption         =   "TOTAL"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Index           =   8
               Left            =   6960
               TabIndex        =   32
               Top             =   840
               Width           =   855
            End
            Begin VB.Line Line6 
               X1              =   5640
               X2              =   5640
               Y1              =   720
               Y2              =   1680
            End
            Begin VB.Line Line5 
               X1              =   4680
               X2              =   4680
               Y1              =   720
               Y2              =   1680
            End
            Begin VB.Line Line4 
               X1              =   3720
               X2              =   6720
               Y1              =   1080
               Y2              =   1080
            End
            Begin VB.Shape Shape3 
               Height          =   975
               Left            =   3720
               Top             =   720
               Width           =   3015
            End
            Begin VB.Line Line3 
               X1              =   2640
               X2              =   2640
               Y1              =   720
               Y2              =   1680
            End
            Begin VB.Line Line2 
               X1              =   720
               X2              =   3600
               Y1              =   1080
               Y2              =   1080
            End
            Begin VB.Line Line1 
               X1              =   1680
               X2              =   1680
               Y1              =   720
               Y2              =   1680
            End
            Begin VB.Shape Shape2 
               Height          =   975
               Left            =   720
               Top             =   720
               Width           =   2895
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Caption         =   "Sand %"
               Height          =   255
               Index           =   7
               Left            =   5760
               TabIndex        =   25
               Top             =   840
               Width           =   855
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Caption         =   "Silt %"
               Height          =   255
               Index           =   6
               Left            =   4800
               TabIndex        =   24
               Top             =   840
               Width           =   855
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Caption         =   "Clay %"
               Height          =   255
               Index           =   5
               Left            =   3840
               TabIndex        =   23
               Top             =   840
               Width           =   855
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Siliciclastic"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   4
               Left            =   3720
               TabIndex        =   22
               Top             =   480
               Width           =   3015
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Caption         =   "Sand %"
               Height          =   255
               Index           =   3
               Left            =   2760
               TabIndex        =   21
               Top             =   840
               Width           =   855
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Caption         =   "Silt %"
               Height          =   255
               Index           =   2
               Left            =   1800
               TabIndex        =   20
               Top             =   840
               Width           =   855
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Caption         =   "Clay %"
               Height          =   255
               Index           =   1
               Left            =   840
               TabIndex        =   19
               Top             =   840
               Width           =   855
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H00808000&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "Calcareous"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Index           =   0
               Left            =   720
               TabIndex        =   18
               Top             =   480
               Width           =   2895
            End
         End
         Begin VB.Frame Frame6 
            Caption         =   "Frame6"
            Height          =   1575
            Left            =   -70200
            TabIndex        =   16
            Top             =   960
            Width           =   4095
         End
         Begin VB.Frame Frame5 
            Caption         =   "Frame5"
            Height          =   1575
            Left            =   -69840
            TabIndex        =   13
            Top             =   960
            Width           =   3735
         End
         Begin VB.TextBox txtColour 
            Height          =   1575
            Left            =   -74640
            TabIndex        =   12
            Top             =   960
            Width           =   4695
         End
         Begin TabDlg.SSTab tabFossils 
            Height          =   1815
            Left            =   -74760
            TabIndex        =   175
            Top             =   720
            Width           =   8655
            _ExtentX        =   15266
            _ExtentY        =   3201
            _Version        =   327681
            Style           =   1
            Tabs            =   7
            TabsPerRow      =   7
            TabHeight       =   520
            ForeColor       =   8388608
            TabCaption(0)   =   "Fossil 1"
            Tab(0).ControlEnabled=   -1  'True
            Tab(0).Control(0)=   "Label17(40)"
            Tab(0).Control(0).Enabled=   0   'False
            Tab(0).Control(1)=   "Label17(41)"
            Tab(0).Control(1).Enabled=   0   'False
            Tab(0).Control(2)=   "cmbDistribution(7)"
            Tab(0).Control(2).Enabled=   0   'False
            Tab(0).Control(3)=   "lstFossilType(0)"
            Tab(0).Control(3).Enabled=   0   'False
            Tab(0).Control(4)=   "Frame15(0)"
            Tab(0).Control(4).Enabled=   0   'False
            Tab(0).ControlCount=   5
            TabCaption(1)   =   "Fossil 2"
            Tab(1).ControlEnabled=   0   'False
            Tab(1).Control(0)=   "Label17(39)"
            Tab(1).Control(0).Enabled=   0   'False
            Tab(1).Control(1)=   "Label17(42)"
            Tab(1).Control(1).Enabled=   0   'False
            Tab(1).Control(2)=   "cmbDistribution(8)"
            Tab(1).Control(3)=   "lstFossilType(1)"
            Tab(1).Control(4)=   "Frame15(1)"
            Tab(1).Control(4).Enabled=   0   'False
            Tab(1).ControlCount=   5
            TabCaption(2)   =   "Fossil 3"
            Tab(2).ControlEnabled=   0   'False
            Tab(2).Control(0)=   "Label17(43)"
            Tab(2).Control(0).Enabled=   0   'False
            Tab(2).Control(1)=   "Label17(44)"
            Tab(2).Control(1).Enabled=   0   'False
            Tab(2).Control(2)=   "cmbDistribution(9)"
            Tab(2).Control(3)=   "lstFossilType(2)"
            Tab(2).Control(4)=   "Frame15(2)"
            Tab(2).Control(4).Enabled=   0   'False
            Tab(2).ControlCount=   5
            TabCaption(3)   =   "Fossil 4"
            Tab(3).ControlEnabled=   0   'False
            Tab(3).Control(0)=   "Label17(45)"
            Tab(3).Control(0).Enabled=   0   'False
            Tab(3).Control(1)=   "Label17(46)"
            Tab(3).Control(1).Enabled=   0   'False
            Tab(3).Control(2)=   "cmbDistribution(10)"
            Tab(3).Control(3)=   "lstFossilType(3)"
            Tab(3).Control(4)=   "Frame15(3)"
            Tab(3).Control(4).Enabled=   0   'False
            Tab(3).ControlCount=   5
            TabCaption(4)   =   "Fossil 5"
            Tab(4).ControlEnabled=   0   'False
            Tab(4).Control(0)=   "Label17(47)"
            Tab(4).Control(0).Enabled=   0   'False
            Tab(4).Control(1)=   "Label17(48)"
            Tab(4).Control(1).Enabled=   0   'False
            Tab(4).Control(2)=   "cmbDistribution(11)"
            Tab(4).Control(3)=   "lstFossilType(4)"
            Tab(4).Control(4)=   "Frame15(4)"
            Tab(4).Control(4).Enabled=   0   'False
            Tab(4).ControlCount=   5
            TabCaption(5)   =   "Fossil 6"
            Tab(5).ControlEnabled=   0   'False
            Tab(5).Control(0)=   "Label17(49)"
            Tab(5).Control(0).Enabled=   0   'False
            Tab(5).Control(1)=   "Label17(50)"
            Tab(5).Control(1).Enabled=   0   'False
            Tab(5).Control(2)=   "cmbDistribution(12)"
            Tab(5).Control(3)=   "lstFossilType(5)"
            Tab(5).Control(4)=   "Frame15(5)"
            Tab(5).Control(4).Enabled=   0   'False
            Tab(5).ControlCount=   5
            TabCaption(6)   =   "Fossil 7"
            Tab(6).ControlEnabled=   0   'False
            Tab(6).Control(0)=   "Label17(51)"
            Tab(6).Control(0).Enabled=   0   'False
            Tab(6).Control(1)=   "Label17(52)"
            Tab(6).Control(1).Enabled=   0   'False
            Tab(6).Control(2)=   "cmbDistribution(13)"
            Tab(6).Control(3)=   "lstFossilType(6)"
            Tab(6).Control(4)=   "Frame15(6)"
            Tab(6).Control(4).Enabled=   0   'False
            Tab(6).ControlCount=   5
            Begin VB.Frame Frame15 
               Caption         =   "Brief Description"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1215
               Index           =   6
               Left            =   -69840
               TabIndex        =   240
               Top             =   480
               Width           =   3255
            End
            Begin VB.ListBox lstFossilType 
               Height          =   1035
               Index           =   6
               Left            =   -72600
               Sorted          =   -1  'True
               TabIndex        =   237
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   13
               Left            =   -74400
               TabIndex        =   236
               Top             =   600
               Width           =   1335
            End
            Begin VB.Frame Frame15 
               Caption         =   "Brief Description"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1215
               Index           =   5
               Left            =   -69840
               TabIndex        =   235
               Top             =   480
               Width           =   3255
            End
            Begin VB.ListBox lstFossilType 
               Height          =   1035
               Index           =   5
               Left            =   -72600
               Sorted          =   -1  'True
               TabIndex        =   232
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   12
               Left            =   -74400
               TabIndex        =   231
               Top             =   600
               Width           =   1335
            End
            Begin VB.Frame Frame15 
               Caption         =   "Brief Description"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1215
               Index           =   4
               Left            =   -69840
               TabIndex        =   230
               Top             =   480
               Width           =   3255
            End
            Begin VB.ListBox lstFossilType 
               Height          =   1035
               Index           =   4
               Left            =   -72600
               Sorted          =   -1  'True
               TabIndex        =   227
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   11
               Left            =   -74400
               TabIndex        =   226
               Top             =   600
               Width           =   1335
            End
            Begin VB.Frame Frame15 
               Caption         =   "Brief Description"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1215
               Index           =   3
               Left            =   -69840
               TabIndex        =   225
               Top             =   480
               Width           =   3255
            End
            Begin VB.ListBox lstFossilType 
               Height          =   1035
               Index           =   3
               Left            =   -72600
               Sorted          =   -1  'True
               TabIndex        =   222
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   10
               Left            =   -74400
               TabIndex        =   221
               Top             =   600
               Width           =   1335
            End
            Begin VB.Frame Frame15 
               Caption         =   "Brief Description"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1215
               Index           =   2
               Left            =   -69840
               TabIndex        =   220
               Top             =   480
               Width           =   3255
            End
            Begin VB.ListBox lstFossilType 
               Height          =   1035
               Index           =   2
               Left            =   -72600
               Sorted          =   -1  'True
               TabIndex        =   217
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   9
               Left            =   -74400
               TabIndex        =   216
               Top             =   600
               Width           =   1335
            End
            Begin VB.Frame Frame15 
               Caption         =   "Brief Description"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1215
               Index           =   1
               Left            =   -69840
               TabIndex        =   215
               Top             =   480
               Width           =   3255
            End
            Begin VB.ListBox lstFossilType 
               Height          =   1035
               Index           =   1
               Left            =   -72600
               Sorted          =   -1  'True
               TabIndex        =   212
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   8
               Left            =   -74400
               TabIndex        =   211
               Top             =   600
               Width           =   1335
            End
            Begin VB.Frame Frame15 
               Caption         =   "Brief Description"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1215
               Index           =   0
               Left            =   5160
               TabIndex        =   210
               Top             =   480
               Width           =   3255
            End
            Begin VB.ListBox lstFossilType 
               Height          =   1035
               Index           =   0
               Left            =   2400
               Sorted          =   -1  'True
               TabIndex        =   189
               Top             =   600
               Width           =   2415
            End
            Begin VB.ComboBox cmbDistribution 
               Height          =   315
               Index           =   7
               Left            =   600
               TabIndex        =   188
               Top             =   600
               Width           =   1335
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   12
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   187
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   12
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   186
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   11
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   185
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   11
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   184
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   10
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   183
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   10
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   182
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   9
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   181
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   9
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   180
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   8
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   179
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   8
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   178
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstAccessory 
               Height          =   1035
               Index           =   7
               Left            =   -72360
               Sorted          =   -1  'True
               TabIndex        =   177
               Top             =   600
               Width           =   2415
            End
            Begin VB.ListBox lstOccurance 
               Height          =   1035
               Index           =   7
               Left            =   -69240
               Sorted          =   -1  'True
               TabIndex        =   176
               Top             =   600
               Width           =   2415
            End
            Begin VB.Label Label17 
               Caption         =   "Fossil Type"
               Height          =   255
               Index           =   52
               Left            =   -72600
               TabIndex        =   239
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   51
               Left            =   -74400
               TabIndex        =   238
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Fossil Type"
               Height          =   255
               Index           =   50
               Left            =   -72600
               TabIndex        =   234
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   49
               Left            =   -74400
               TabIndex        =   233
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Fossil Type"
               Height          =   255
               Index           =   48
               Left            =   -72600
               TabIndex        =   229
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   47
               Left            =   -74400
               TabIndex        =   228
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Fossil Type"
               Height          =   255
               Index           =   46
               Left            =   -72600
               TabIndex        =   224
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   45
               Left            =   -74400
               TabIndex        =   223
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Fossil Type"
               Height          =   255
               Index           =   44
               Left            =   -72600
               TabIndex        =   219
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   43
               Left            =   -74400
               TabIndex        =   218
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Fossil Type"
               Height          =   255
               Index           =   42
               Left            =   -72600
               TabIndex        =   214
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   39
               Left            =   -74400
               TabIndex        =   213
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Fossil Type"
               Height          =   255
               Index           =   41
               Left            =   2400
               TabIndex        =   209
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   40
               Left            =   600
               TabIndex        =   208
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   38
               Left            =   -72360
               TabIndex        =   207
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   37
               Left            =   -74400
               TabIndex        =   206
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   36
               Left            =   -69240
               TabIndex        =   205
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   35
               Left            =   -72360
               TabIndex        =   204
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   34
               Left            =   -74400
               TabIndex        =   203
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   33
               Left            =   -69240
               TabIndex        =   202
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   32
               Left            =   -72360
               TabIndex        =   201
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   31
               Left            =   -74400
               TabIndex        =   200
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   30
               Left            =   -69240
               TabIndex        =   199
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   29
               Left            =   -72360
               TabIndex        =   198
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   28
               Left            =   -74400
               TabIndex        =   197
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   27
               Left            =   -69240
               TabIndex        =   196
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   26
               Left            =   -72360
               TabIndex        =   195
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   25
               Left            =   -74400
               TabIndex        =   194
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   24
               Left            =   -69240
               TabIndex        =   193
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Accessory Type"
               Height          =   255
               Index           =   23
               Left            =   -72360
               TabIndex        =   192
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Distribution"
               Height          =   255
               Index           =   22
               Left            =   -74400
               TabIndex        =   191
               Top             =   360
               Width           =   1815
            End
            Begin VB.Label Label17 
               Caption         =   "Occurance"
               Height          =   255
               Index           =   21
               Left            =   -69240
               TabIndex        =   190
               Top             =   360
               Width           =   1815
            End
         End
         Begin VB.Label Range 
            Caption         =   "Dominant Type"
            Height          =   255
            Index           =   9
            Left            =   -72600
            TabIndex        =   131
            Top             =   840
            Width           =   1215
         End
         Begin VB.Label Label14 
            Caption         =   "Dominant"
            Height          =   255
            Index           =   2
            Left            =   -69960
            TabIndex        =   97
            Top             =   840
            Width           =   1455
         End
         Begin VB.Label Label14 
            Caption         =   "Range From / To"
            Height          =   255
            Index           =   1
            Left            =   -71640
            TabIndex        =   96
            Top             =   840
            Width           =   1455
         End
         Begin VB.Label Label14 
            Caption         =   "Porosity Type"
            Height          =   255
            Index           =   0
            Left            =   -73440
            TabIndex        =   88
            Top             =   840
            Width           =   1455
         End
         Begin VB.Label Range 
            Caption         =   "Range From / To"
            Height          =   255
            Index           =   11
            Left            =   -74400
            TabIndex        =   71
            Top             =   840
            Width           =   1455
         End
         Begin VB.Label Label7 
            Caption         =   "Dominant Type"
            Height          =   255
            Left            =   -72600
            TabIndex        =   15
            Top             =   840
            Width           =   1215
         End
         Begin VB.Label Label6 
            Caption         =   "Range From / To"
            Height          =   255
            Left            =   -74400
            TabIndex        =   14
            Top             =   840
            Width           =   1335
         End
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Lithology"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   9495
      Begin VB.ComboBox cmbLithologyPC 
         Height          =   315
         Left            =   6840
         TabIndex        =   6
         Top             =   480
         Width           =   735
      End
      Begin VB.ComboBox cmbLithology 
         Height          =   315
         Left            =   4080
         TabIndex        =   3
         Top             =   480
         Width           =   2655
      End
      Begin VB.ComboBox cmbLithologyQualifier 
         Height          =   315
         Left            =   1320
         TabIndex        =   2
         Top             =   480
         Width           =   2655
      End
      Begin VB.Label Label3 
         Caption         =   "%"
         Height          =   255
         Left            =   7680
         TabIndex        =   7
         Top             =   600
         Width           =   255
      End
      Begin VB.Label Label2 
         Caption         =   "Qualifier"
         Height          =   255
         Left            =   1320
         TabIndex        =   5
         Top             =   240
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "Main Lithology"
         Height          =   255
         Left            =   4080
         TabIndex        =   4
         Top             =   240
         Width           =   1935
      End
   End
   Begin VB.Frame frmDescriptions 
      Caption         =   "Auto Description"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   120
      TabIndex        =   0
      Top             =   4560
      Width           =   9495
      Begin VB.TextBox txtFluorDescription 
         Height          =   1215
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   269
         Top             =   600
         Visible         =   0   'False
         Width           =   9015
      End
      Begin VB.CheckBox Check1 
         Caption         =   "AutoText"
         Height          =   255
         Left            =   8160
         TabIndex        =   62
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtAutoDescription 
         Height          =   1215
         Left            =   240
         TabIndex        =   8
         Top             =   600
         Width           =   9015
      End
      Begin VB.Label lblIntervalDescription 
         Caption         =   "1400 - 1405 m   CLAYSTONE 60%"
         Height          =   255
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   7335
      End
   End
End
Attribute VB_Name = "frmDetailedCuttings"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private sDescription As String
Private sOld As String

Private Sub btnOK_Click()
Hide

End Sub

Public Sub InitialiseAdd()
    
    Dim i As Integer
On Error Resume Next
    lblIntervalDescription.Caption = frmCuttingsHeader.frameLithologies.Caption
     
    Call SetupLithologyCombo(cmbLithology)
    Call SetupLithologyQualifier(cmbLithologyQualifier)
    Call SetupLithologyPC(cmbLithologyPC)
    For i = 0 To 1
        Call SetupCrystalSize(lstCrystalSize(i))
    Next i
    For i = 0 To 1
        Call SetupHardness(lstHardness(i))
    Next i
    For i = 0 To 1
        Call SetupFracture(lstFracture(i))
    Next i
    For i = 0 To 1
        Call SetupRoundness(lstRoundness(i))
    Next i
    For i = 0 To 1
        Call SetupSorting(lstSorting(i))
    Next i
    For i = 0 To 1
        Call SetupGrainSurface(lstGrainSurface(i))
    Next i
    For i = 0 To 1
        Call SetupCrystalShape(lstCrystalShape(i))
    Next i
    For i = 0 To 1
        Call SetupPorosity(lstPorosity(i))
    Next i
    Call SetupCarbonate(lstCarbonate)
    Call SetupSiliciclastic(lstSiliciclastic)
    lstCarbonate.Visible = False
    lstSiliciclastic.Visible = True
    optLithology(0).Value = True
    optLithology(1).Value = False
    For i = 0 To 2
        Call SetupDistributionPC(cmbCementPC(i))
    Next i
    For i = 0 To 2
        Call SetupCementTypes(lstCements(i))
    Next i
    For i = 0 To 5
        Call SetupCementDegree(lstDegree(i))
    Next i
    For i = 0 To 6
        Call SetupAccessories(lstAccessory(i))
    Next i
    For i = 0 To 13
        Call SetupDistributionPC(cmbDistribution(i))
    Next i
    For i = 0 To 6
        Call SetupAccessoryOccurance(lstOccurance(i))
    Next i
    For i = 0 To 6
        Call SetupFossilTypes(lstFossilType(i))
    Next i
    Call SetupLithologyPC(cmbHCDistribution)
    Call SetupHCOdour(lstOdour)
    Call SetupLithologyPC(cmbFluorPC)
    For i = 0 To 7
        Call SetupIntensity(lstHCIntensity(i))
    Next i
    For i = 0 To 1
        Call SetupDirectDistribution(lstHCDistribution(i))
    Next i
    For i = 0 To 3
        Call SetupCutRate(lstCutRate(i))
    Next i
    'For i = 0 To 1
        'Call SetupIntensity(lstCutIntensity(i))
    'Next i
    For i = 0 To 3
        Call SetupCutType(lstCutType(i))
    Next i
    For i = 0 To 1
        Call SetupResidualRing(lstResidualRing(i))
    Next i
End Sub

Private Sub SetupLithologyCombo(C As Control)
   On Error Resume Next
    C.AddItem "Anhydrite"
    C.AddItem "Basalt"
    C.AddItem "Breccia"
    C.AddItem "Calcarenite"
    C.AddItem "Calcilutite"
    C.AddItem "Calcisiltite"
    C.AddItem "Chert"
    C.AddItem "Claystone"
    C.AddItem "Coal"
    C.AddItem "Conglomerate"
    C.AddItem "Coquina"
    C.AddItem "Dolerite"
    C.AddItem "Dolomite"
    C.AddItem "Gypsum"
    C.AddItem "Halite"
    C.AddItem "Limestone"
    C.AddItem "Marl"
    C.AddItem "Metasediments"
    C.AddItem "Mudstone"
    C.AddItem "Sandstone"
    C.AddItem "Shale"
    C.AddItem "Siltstone"
    C.AddItem "Volcanics"

End Sub

Private Sub SetupLithologyQualifier(C As Control)
On Error Resume Next
    C.AddItem "Arenaceous"
    C.AddItem "Argillaceous"
    C.AddItem "Arkosic"
    C.AddItem "Calcareous"
    C.AddItem "Carbonaceous"
    C.AddItem "Chalky"
    C.AddItem "Conglomeratic"
    C.AddItem "Dolomitic"
    C.AddItem "Feldspathic"
    C.AddItem "Fossiliferous"
    C.AddItem "Glauconitic"
    C.AddItem "Lithic"
    C.AddItem "Pyritic"
    C.AddItem "Sideritic"
    C.AddItem "Siliceous"
    C.AddItem "Silty"

End Sub

Private Sub SetupLithologyPC(C As Control)
On Error Resume Next
    C.AddItem "0"
    C.AddItem "10"
    C.AddItem "20"
    C.AddItem "30"
    C.AddItem "40"
    C.AddItem "50"
    C.AddItem "60"
    C.AddItem "70"
    C.AddItem "80"
    C.AddItem "90"
    C.AddItem "100"

End Sub

Private Sub cmbLithologyQualifier_LostFocus()
    Dim sString As String
    'Updates the Interval Description Caption
    sString = cmbLithologyQualifier.Text
    UpdateIntervalCaption (sString)
    
End Sub


Private Sub cmdAdd_Click(Index As Integer)
    Dim sHardnes As String
    Dim i As Integer
    Dim iSelected As Integer
    On Error Resume Next
    
    
    Select Case Index
    Case 0
        UpdateDescription (txtColour.Text)
    Case 1
        sOld = sDescription
        With lstHardness(0)
            If .SelCount > 2 Then
                MsgBox ("Only Selct 2 Items in the 1st List Box")
            ElseIf .SelCount = 2 Then
                iSelected = 0
                For i = 0 To .ListCount - 1
                    If .Selected(i) Then
                        iSelected = iSelected + 1
                        If iSelected = 1 Then
                            .ListIndex = i
                            sDescription = sDescription & " " & LCase(.List(i)) & " "
                            txtAutoDescription.Text = sDescription
                        Else
                            sDescription = sDescription & "to " & LCase(.List(i)) & ", "
                            txtAutoDescription.Text = sDescription
                        End If
                    End If
                Next i
            ElseIf .SelCount = 1 Then
                MsgBox ("Use the Dominant box for making only one selection")
            End If
            If .SelCount = 0 Or iSelected = 2 Then
                With lstHardness(1)
                    If .SelCount = 0 Then
                        MsgBox ("No Items Selected - Select an item to Proceed")
                    ElseIf .SelCount = 1 Then
                        For i = 0 To .ListCount - 1
                            If .Selected(i) Then
                                sDescription = sDescription & "dominantly " & LCase(.List(i)) & ", "
                                txtAutoDescription.Text = sDescription
                            End If
                        Next i
                    End If
                End With
            End If
        End With
    End Select
End Sub

Private Sub cmdUndo_Click(Index As Integer)
    
    txtAutoDescription.Text = sOld
    
End Sub

Private Sub Form_Load()
  Centre Me
End Sub

Private Sub SetupCrystalSize(C As Control)
On Error Resume Next
        C.AddItem "Crypto-Crystalline"
        C.AddItem "Micro-Crystalline"
        C.AddItem "Crystalline"
        C.AddItem "Mega-Crystalline"

End Sub

Private Sub SetupHardness(C As Control)
On Error Resume Next
        C.AddItem "Loose"
        C.AddItem "Friable"
        C.AddItem "Mod Friable"
        C.AddItem "Amorphous"
        C.AddItem "Dispersive"
        C.AddItem "Sticky"
        C.AddItem "Soft"
        C.AddItem "Firm"
        C.AddItem "Mod Hard"
        C.AddItem "Hard"
        C.AddItem "Very Hard"
        

End Sub

Private Sub SetupFracture(C As Control)
    On Error Resume Next
        C.AddItem "Conchoidal"
        C.AddItem "Sub-Conchoidal"
        C.AddItem "Angular"
        C.AddItem "Even"
        C.AddItem "Hackly"
        C.AddItem "Crumbly"
        C.AddItem "Blocky"
        C.AddItem "Sub-Blocky"
        C.AddItem "Sub-Fissile"
        C.AddItem "Fissile"
        C.AddItem "Splintery"
        C.AddItem "Papery"
        
End Sub

Private Sub SetupRoundness(C As Control)
        On Error Resume Next
        C.AddItem "Very Angular"
        C.AddItem "Angular"
        C.AddItem "Sub-Angular"
        C.AddItem "Sub-Rounded"
        C.AddItem "Rounded"
        C.AddItem "Well Rounded"
        
End Sub

Private Sub SetupSorting(C As Control)
        On Error Resume Next
        C.AddItem "Very Poorly Sorted"
        C.AddItem "Poorly Sorted"
        C.AddItem "Mod well Sorted"
        C.AddItem "Well Sorted"
        C.AddItem "Very Well Sorted"
        
End Sub

Private Sub SetupGrainSurface(C As Control)
On Error Resume Next
        C.AddItem "Polished"
        C.AddItem "Frosted"
        C.AddItem "Pitted"
        C.AddItem "Striated"
        C.AddItem "Faceted"
        C.AddItem "Clear"
        C.AddItem "Waxy"
        C.AddItem "Smooth"
        C.AddItem "Vitreous"
        C.AddItem "Sub-Vitreous"
        C.AddItem "Earthy"
        C.AddItem "Sucrosic"
        

End Sub

Private Sub SetupCrystalShape(C As Control)
On Error Resume Next
        C.AddItem "Euhedral"
        C.AddItem "Subhedral"
        C.AddItem "Anhedral"
        C.AddItem "Fiberous"
        C.AddItem "Scaley"
        

End Sub


Private Sub lstCrystalShape_LostFocus(Index As Integer)
        
        'UpdateDescription (lstCrystalShape(Index))
        
End Sub


Private Sub optLithology_Click(Index As Integer)
    If Index = 0 Then
        lstSiliciclastic.Visible = True
        lstCarbonate.Visible = False
        optLithology(1).Value = False
    ElseIf Index = 1 Then
        lstCarbonate.Visible = True
        lstSiliciclastic.Visible = False
        optLithology(0).Value = False
    End If
    
End Sub

Private Sub SSTab2_DblClick()

End Sub

Private Sub tabElements_Click(PreviousTab As Integer)
    On Error Resume Next
    'Checks to see if anything has been placed in the Sand% composition
    'textbox.  If not then disable the grainsize ta textboxes.
    If tabElements.Tab = 4 Then
        If Len(txtCompPC(0).Text) > 0 Then
            txtMatrix.Enabled = True
        ElseIf Len(txtCompPC(1).Text) > 0 Then
            txtMatrix.Enabled = True
        ElseIf Len(txtCompPC(3).Text) > 0 Then
            txtMatrix.Enabled = True
        ElseIf Len(txtCompPC(4).Text) > 0 Then
            txtMatrix.Enabled = True
        Else
            txtMatrix.Enabled = False
        End If
    End If
    'If the Fluorescence tab is clicked make the fluor description
    'textbox visible and hide the autodescription text box.
    If tabElements.Tab = 9 Then
        txtFluorDescription.Visible = True
        txtAutoDescription.Visible = False
    Else
        txtFluorDescription.Visible = False
        txtAutoDescription.Visible = True
    End If
    
    'Copy the Clay and Silt size composition to the matrix tab.
    txtCalcClay.Text = txtCompPC(0).Text
    txtCalcSilt.Text = txtCompPC(1).Text
    txtSilicaClay.Text = txtCompPC(3).Text
    txtSilicaSilt.Text = txtCompPC(4).Text
    
End Sub

Private Sub tabTexture_Click(PreviousTab As Integer)
    
    On Error Resume Next
    Dim i As Integer
    If txtCompPC(2) = "" And txtCompPC(5) = "" Then
        For i = 0 To 7
            txtGrainSize(i).Enabled = False
        Next i
    Else
        For i = 0 To 7
            txtGrainSize(i).Enabled = True
        Next i
    End If
End Sub


Private Sub UpdateDescription(s As String)
On Error Resume Next
        sOld = txtAutoDescription.Text
        sDescription = sOld & s
        txtAutoDescription.Text = sDescription
        'sOld = sDescription
        
End Sub

Private Sub SetupPorosity(C As Control)
        On Error Resume Next
        C.AddItem "Nil         0%"
        C.AddItem "Tight      0-5%"
        C.AddItem "Poor       5-10%"
        C.AddItem "Fair      10-15%"
        C.AddItem "Good      15-20%"
        C.AddItem "V.Good    20-25%"
        C.AddItem "Excellent >25%"
        
End Sub

Private Sub SetupCarbonate(C As Control)
        On Error Resume Next
        C.AddItem "Interparticle"
        C.AddItem "Intraparticle"
        C.AddItem "Intercrystalline"
        C.AddItem "Vuggy"
        C.AddItem "Moldic"
        C.AddItem "Fracture"
        C.AddItem "Burrow"
        C.AddItem "Boring"
        C.AddItem "Shrinkage"
        C.AddItem "Breccia"
End Sub

Private Sub SetupSiliciclastic(C As Control)
        On Error Resume Next
        C.AddItem "Intergranular"
        C.AddItem "Moldic"
        C.AddItem "Fracture"

End Sub

Private Sub SetupDistributionPC(C As Control)

On Error Resume Next
    C.AddItem "trace"
    C.AddItem "rare"
    C.AddItem "minor"
    C.AddItem "common"
    C.AddItem "abundant"
    C.AddItem "2"
    C.AddItem "5"
    C.AddItem "10"
    C.AddItem "15"
    C.AddItem "20"
    C.AddItem "25"
    C.AddItem "50"

End Sub

Private Sub SetupCementTypes(C As Control)
On Error Resume Next
        C.AddItem "Anhydritic"
        C.AddItem "Calcareous"
        C.AddItem "Dolomitic"
        C.AddItem "Pyritic"
        C.AddItem "Quartz Overgrowths"
        C.AddItem "Sideritic"
        C.AddItem "Siliceous"
    
End Sub

Private Sub SetupCementDegree(C As Control)
On Error Resume Next
        C.AddItem "Very Weak"
        C.AddItem "Weak"
        C.AddItem "Moderately Strong"
        C.AddItem "Strong"
        C.AddItem "Very Strong"
        
End Sub

Private Sub SetupAccessories(C As Control)
        On Error Resume Next
        C.AddItem "Pyrite"
        C.AddItem "Siderite"
        C.AddItem "Calcite"
        C.AddItem "Ankerite"
        C.AddItem "Dolomite"
        C.AddItem "Halite"
        C.AddItem "Gypsum"
        C.AddItem "Lithics"
        C.AddItem "Jasper"
        C.AddItem "Metasediments"
        C.AddItem "Raliolaria"
End Sub

Private Sub SetupAccessoryOccurance(C As Control)
On Error Resume Next
        C.AddItem "Disseminated"
        C.AddItem "Aggregated"
        C.AddItem "Laminae"
        C.AddItem "Clusters"
        C.AddItem "Fossil Replacement"
        C.AddItem "Fracture Lining'"
        C.AddItem "Vug Lining"
        C.AddItem "Vein Filling"
        
End Sub

Private Sub SetupFossilTypes(C As Control)
On Error Resume Next
        C.AddItem "Foraminifera"
        C.AddItem "Ostracods"
        C.AddItem "Bryozoa"
        C.AddItem "Corals"
        C.AddItem "Algae"
        C.AddItem "Crinoids"
        C.AddItem "Brachiopods"
        C.AddItem "Gastrapods"
        C.AddItem "Inoceramus"
        
End Sub

Private Sub SetupHCOdour(C As Control)
        On Error Resume Next
        C.AddItem "Nil"
        C.AddItem "Very Weak"
        C.AddItem "Weak"
        C.AddItem "Moderate"
        C.AddItem "Moderately Strong"
        C.AddItem "Strong"
        C.AddItem "Very Strong"
        
End Sub

Private Sub SetupIntensity(C As Control)
On Error Resume Next
        C.AddItem "Dim"
        C.AddItem "Very Dull"
        C.AddItem "Dull"
        C.AddItem "Moderately Bright"
        C.AddItem "Bright"
        C.AddItem "Very Bright"
        
End Sub

Private Sub SetupDirectDistribution(C As Control)
On Error Resume Next
        C.AddItem "Pinpoint"
        C.AddItem "Spottted"
        C.AddItem "Patchy"
        C.AddItem "Solid"
        
End Sub

Private Sub SetupCutRate(C As Control)
On Error Resume Next
        C.AddItem "Instant"
        C.AddItem "Very Fast"
        C.AddItem "Fast"
        C.AddItem "Moderately Fast"
        C.AddItem "Slow"
        C.AddItem "Very Slow"
        C.AddItem "Nil"

End Sub

Private Sub SetupCutType(C As Control)
On Error Resume Next
        C.AddItem "Diffuse"
        C.AddItem "Bleeding"
        C.AddItem "Streaming"
        C.AddItem "Blooming"
        
End Sub

Private Sub UpdateIntervalCaption(sString As String)
On Error Resume Next
    Dim sCaption As String
    
    sCaption = lblIntervalDescription
    sCaption = sCaption & " - " & UCase(sString)
    lblIntervalDescription.Caption = sCaption

End Sub

Private Sub txtAutoDescription_Change()

    sDescription = txtAutoDescription.Text
End Sub

Private Sub txtCompPC_Change(Index As Integer)

    UpdateSumTotal
    
End Sub

Private Sub UpdateSumTotal()
    On Error Resume Next
    Dim dtotal As Double
    Dim i As Integer
    
    
    ' Updates the percentages entered
    ' Avoid divide by zero errors
    dtotal = 0
    ' Add up Lithology composition percentages
    For i = 0 To 5
        dtotal = dtotal + S2D(txtCompPC(i).Text)
    Next i
    If dtotal = 100 Then
        txtCompPCTotal.ForeColor = &H8000&
        txtCompPCTotal.Text = dtotal
    Else
        txtCompPCTotal.ForeColor = &HFF&
        txtCompPCTotal.Text = dtotal
    End If
    
End Sub

Private Sub txtGrainSize_Change(Index As Integer)
    
    UpdateGrainSizeTotal
    
End Sub

Private Sub UpdateGrainSizeTotal()
On Error Resume Next
    Dim dtotal As Double
    Dim i As Integer
    
    
    ' Updates the percentages entered
    ' Avoid divide by zero errors
    dtotal = 0
    ' Add up Lithology composition percentages
    For i = 0 To 7
        dtotal = dtotal + S2D(txtGrainSize(i).Text)
    Next i
    If dtotal = 100 Then
        txtGrainSizeTotal.ForeColor = &H8000&
        txtGrainSizeTotal.Text = dtotal
    Else
        txtGrainSizeTotal.ForeColor = &HFF&
        txtGrainSizeTotal.Text = dtotal
    End If

End Sub

Private Sub SetupResidualRing(C As Control)
        On Error Resume Next
        C.AddItem "Nil"
        C.AddItem "Trace Residue"
        C.AddItem "Patchy Residue"
        C.AddItem "Thin Residual Ring"
        C.AddItem "Thick Residual Ring"
        C.AddItem "Thin Film Residue"
        C.AddItem "Thick Film Residue"
        C.AddItem "Very Slow"
        
End Sub
