VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "User"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_iUserID As Integer
Private m_sUserName As String
Private m_sFirstName As String
Private m_sSurname As String

Private m_bIsValidUser As Boolean

Public Function GetUser(UserName As String, Password As String) As User
    Dim pUser As New User
    With modMain.DbInstance
        .SelectData "Select * FROM [User]", adCmdText
        Do While Not .RS.EOF
            pUser.FirstName = .RS("FirstName")
            pUser.Surname = .RS("Surname")
            pUser.UserID = .RS("UserID")
            .RS.MoveNext
        Loop
    End With
    Set GetUser = pUser
End Function


Public Property Get IsValidUser() As Boolean

    IsValidUser = m_bIsValidUser

End Property

Public Property Let IsValidUser(ByVal bNewValue As Boolean)

    m_bIsValidUser = bNewValue

End Property


Public Property Get UserID() As Integer

    UserID = m_iUserID

End Property

Public Property Get UserName() As String

    UserName = m_sUserName

End Property

Public Property Get FirstName() As String

    FirstName = m_sFirstName

End Property

Public Property Get Surname() As String

    Surname = m_sSurname

End Property

Public Property Let Surname(ByVal sNewValue As String)

    m_sSurname = sNewValue

End Property

Public Property Let FirstName(ByVal sNewValue As String)

    m_sFirstName = sNewValue

End Property

Public Property Let UserName(ByVal sNewValue As String)

    m_sUserName = sNewValue

End Property

Public Property Let UserID(ByVal iNewValue As Integer)

    m_iUserID = iNewValue

End Property
