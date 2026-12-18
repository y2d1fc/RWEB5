VERSION 5.00
Object = "{02B5E320-7292-11CF-93D5-0020AF99504A}#1.0#0"; "MSCHART.OCX"
Begin VB.Form frmPressurePlot 
   Caption         =   "Pressure Plot"
   ClientHeight    =   6600
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10365
   LinkTopic       =   "Form1"
   ScaleHeight     =   6600
   ScaleWidth      =   10365
   Begin VB.CommandButton Command1 
      Caption         =   "Close"
      Height          =   495
      Left            =   8640
      TabIndex        =   1
      Top             =   5640
      Width           =   1335
   End
   Begin MSChartLib.MSChart MSChart1 
      Height          =   6375
      Left            =   120
      OleObjectBlob   =   "PressurePlot.frx":0000
      TabIndex        =   0
      Top             =   120
      Width           =   8055
   End
End
Attribute VB_Name = "frmPressurePlot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
    Unload Me
End Sub
