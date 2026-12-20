VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 1  'vbSimpleBound
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "TestBinder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_bMyName As String

Public Property Get MyName() As String
Attribute MyName.VB_MemberFlags = "24"

    MyName = m_bMyName

End Property

Public Property Let MyName(ByVal bNewValue As String)

    m_bMyName = bNewValue

End Property


