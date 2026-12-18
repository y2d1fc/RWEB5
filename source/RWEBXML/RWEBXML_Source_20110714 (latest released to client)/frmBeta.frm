VERSION 5.00
Begin VB.Form frmBeta 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "R-WEB XML Beta Disclaimer"
   ClientHeight    =   5475
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   7590
   Icon            =   "frmBeta.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5475
   ScaleWidth      =   7590
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdClose 
      Caption         =   "&Close"
      Height          =   405
      Left            =   2685
      TabIndex        =   1
      Top             =   4920
      WhatsThisHelpID =   3043
      Width           =   2130
   End
   Begin VB.TextBox txtBeta 
      BackColor       =   &H00FFFFFF&
      Height          =   4680
      Left            =   0
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Text            =   "frmBeta.frx":030A
      Top             =   -15
      Width           =   7545
   End
End
Attribute VB_Name = "frmBeta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit



'=========================================================================
' ## Close button
'=========================================================================
Private Sub cmdClose_Click()
    Unload Me
End Sub


'=========================================================================
' ## Form_Load
' ## Sets the text to display on the form.
'=========================================================================
Private Sub Form_Load()
    txtBeta.Text = vbCrLf & vbCrLf & _
    "R-WEB Import/Export Tool is Beta Software Only" & vbCrLf & _
    "----------------------------------------------------------" & vbCrLf & _
    vbCrLf & vbCrLf & _
    "What is Beta Software?" & _
    vbCrLf & vbCrLf & _
    "In software development, testing is usually required before release to the general public. This phase of development is known as the alpha phase. Testing during this phase is known as alpha testing." & _
    vbCrLf & vbCrLf & _
    "Once the alpha phase is complete, development enters the beta phase. Versions of the software, known as beta-versions, are released to a limited audience outside of the company. The software is released to groups of people so that further testing can ensure the product has few faults or bugs. This software may appear to work well, however there may still be bugs in the software that have not been discovered yet." & _
    vbCrLf & vbCrLf & vbCrLf & vbCrLf & _
    "Disclaimer of Warranty." & _
    vbCrLf & vbCrLf & _
    "THE SOFTWARE IS PROVIDED ONLY FOR EVALUATION PURPOSES ON AN ""AS IS"" BASIS. LICENSOR EXPRESSLY DISCLAIMS ALL WARRANTIES, INCLUDING THE IMPLIED WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE, AND NON-INFRINGEMENT." & _
    vbCrLf & vbCrLf & vbCrLf & vbCrLf & _
    "Limitation of Liability." & _
    vbCrLf & vbCrLf & _
    "IN NO EVENT WILL LICENSOR BE LIABLE FOR ANY DAMAGES, INCLUDING LOST PROFITS OR DATA, OR OTHER INCIDENTAL OR CONSEQUENTIAL DAMAGES, ARISING OUT OF THE USE OR INABILITY TO USE THE SOFTWARE OR ANY DATA SUPPLIED THEREWITH, EVEN IF LICENSOR HAS BEEN ADVISED OF THE POSSIBILITY OF SUCH DAMAGES, OR FOR ANY CLAIM BY ANY OTHER PARTY. In no case will Licensor's liability for damages hereunder exceed fifty dollars (US $50)."
End Sub
