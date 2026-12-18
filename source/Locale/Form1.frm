VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   4710
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6525
   LinkTopic       =   "Form1"
   ScaleHeight     =   4710
   ScaleWidth      =   6525
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox List1 
      Height          =   3960
      Left            =   0
      TabIndex        =   1
      Top             =   105
      Width           =   6420
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   465
      Left            =   15
      TabIndex        =   0
      Top             =   4170
      Width           =   1800
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub Form_Load()
    Dim oLocaleSettings  As CGLocaleSettings.LocaleSettings
    Dim i As Integer
    
    Set oLocaleSettings = New LocaleSettings
    
    With oLocaleSettings
        
        
        List1.AddItem "Language Name = " & .SysLanguageName
        
        List1.AddItem "Currency = " & .CurrencySpecifier
        List1.AddItem "DateFormat =  " & .DateFormat & " Example = " & Format(Now(), .DateFormat)
        List1.AddItem "Decimal Specifier = " & .DecimalSpecifier
        List1.AddItem "Number Format = " & .NumberFormat & " Example = " & Format("123456.789", .NumberFormat)
        List1.AddItem "System Language ID = " & .SysLanguageID
        List1.AddItem "Thousand Specifier = " & .ThousandSpecifier
        List1.AddItem "Time Format = " & .TimeFormat & " Example = " & Format$(Now(), .TimeFormat)
        
        For i = 1 To 12
            List1.AddItem "month " & i & " = " & .MonthName(i)
        Next
        For i = 1 To 7
            List1.AddItem "Day " & i & " = " & .DayName(i)
        Next
        For i = 1 To 12
            List1.AddItem "shortmonth " & i & " = " & .ShortMonthName(i)
        Next
        For i = 1 To 7
            List1.AddItem "shortDay " & i & " = " & .ShortDayName(i)
        Next
        List1.AddItem "Country = " & .Country
        List1.AddItem "NativeLang = " & .LanguageName
        List1.AddItem "NativeCont = " & .NativecountryName
        
    End With
    Set oLocaleSettings = Nothing
    

End Sub
