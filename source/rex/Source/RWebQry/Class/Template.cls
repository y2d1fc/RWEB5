VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Template"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

'Class          : Template
'Abstract       : Encapsulate Template
'Author         : Dany Irawan
'Created        : June 08, 2005
'Dependency     : TemplateGroup
'Modifications  : -
'


Option Explicit

Private Const ERROR_BASE As Long = 1300000

Private mvarTemplateID As String
Private mvarGroup As TemplateGroup
Private mvarGroupID As String
Private mvarCustomName As String
Private mvarBaseType As Template
Private mvarBaseTypeID As String
Private mvarTemplateType As String
Private mvarExportFormat As String
Private mvarDescription As String
Private mvarIsInternal As Boolean
Private mvarIsPrivate As Boolean
Private mvarIsReadOnly As Boolean
Private mvarUserID As String
Private mvarSQLFromClause As String
Private mvarRecordType As String
Private mvarCreatedDate As Date
Private mvarCreatedBy As String
Private mvarModifiedBy As String
Private mvarModifiedDate As Date

Public Property Let ModifiedDate(ByVal Value As Date)
    mvarModifiedDate = Value
End Property

Public Property Get ModifiedDate() As Date
    ModifiedDate = mvarModifiedDate
End Property

Public Property Let ModifiedBy(ByVal Value As String)
    mvarModifiedBy = Value
End Property

Public Property Get ModifiedBy() As String
    ModifiedBy = mvarModifiedBy
End Property

Public Property Let CreatedBy(ByVal Value As String)
    mvarCreatedBy = Value
End Property

Public Property Get CreatedBy() As String
    CreatedBy = mvarCreatedBy
End Property

Public Property Let CreatedDate(ByVal Value As Date)
    mvarCreatedDate = Value
End Property

Public Property Get CreatedDate() As Date
    CreatedDate = mvarCreatedDate
End Property

Public Property Let UserID(ByVal Value As String)
    mvarUserID = Value
End Property

Public Property Get UserID() As String
    UserID = mvarUserID
End Property

Public Property Let IsReadOnly(ByVal Value As Boolean)
    mvarIsReadOnly = Value
End Property

Public Property Get IsReadOnly() As Boolean
    IsReadOnly = mvarIsReadOnly
End Property

Public Property Let IsPrivate(ByVal Value As Boolean)
    mvarIsPrivate = Value
End Property

Public Property Get IsPrivate() As Boolean
    IsPrivate = mvarIsPrivate
End Property

Public Property Let IsInternal(ByVal Value As Boolean)
    mvarIsInternal = Value
End Property

Public Property Get IsInternal() As Boolean
    IsInternal = mvarIsInternal
End Property

Public Property Let Description(ByVal Value As String)
    mvarDescription = Value
End Property

Public Property Get Description() As String
    Description = mvarDescription
End Property

Public Property Let ExportFormat(ByVal Value As String)
    mvarExportFormat = Value
End Property

Public Property Get ExportFormat() As String
    ExportFormat = mvarExportFormat
End Property

Public Property Set BaseType(ByVal Value As Template)
    Set mvarBaseType = Value
End Property

Public Property Let BaseType(ByVal Value As Template)
    Set mvarBaseType = Value
End Property

Public Property Get BaseType() As Template
    Set BaseType = mvarBaseType
End Property

Public Property Let BaseTypeID(ByVal Value As String)
    mvarBaseTypeID = Value
End Property

Public Property Get BaseTypeID() As String
    BaseTypeID = mvarBaseTypeID
End Property

Public Property Let TemplateType(ByVal Value As String)
    mvarTemplateType = Value
End Property

Public Property Get TemplateType() As String
    TemplateType = mvarTemplateType
End Property

Public Property Let CustomName(ByVal Value As String)
    mvarCustomName = Value
End Property

Public Property Get CustomName() As String
    CustomName = mvarCustomName
End Property

Public Property Let Group(ByVal Value As TemplateGroup)
    Set mvarGroup = Value
End Property

Public Property Get Group() As TemplateGroup
    Set Group = mvarGroup
End Property

Public Property Let GroupID(ByVal Value As String)
    mvarGroupID = Value
End Property

Public Property Get GroupID() As String
    GroupID = mvarGroupID
End Property

Public Property Let TemplateID(ByVal Value As String)
    mvarTemplateID = Value
End Property

Public Property Get TemplateID() As String
    TemplateID = mvarTemplateID
End Property

Public Property Let SQLFromClause(ByVal Value As String)
    mvarSQLFromClause = Value
End Property

Public Property Get SQLFromClause() As String
    SQLFromClause = mvarSQLFromClause
End Property

Public Property Let RecordType(ByVal Value As String)
    mvarRecordType = Value
End Property

Public Property Get RecordType() As String
    RecordType = mvarRecordType
End Property


