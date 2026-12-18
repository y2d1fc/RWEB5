VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CLitho"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'ARS-20130411
'this class is similarh with LithologyDetail class in TvsD or RWeb6 project

Public LithoId As String
Public LithoHeaderId As String
Public Seq As Integer
Public Lithology As Integer
Public Percent As Integer
Public Key As String
