VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SqlServer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Private pCommand As ADODB.Command
Private Const mc_sClass As String = "SqlServer"
Private pRecordSet As ADODB.Recordset
Private m_sConnectionString As String

Public Property Let ConnectionString(ByVal sNewValue As String)

    m_sConnectionString = sNewValue

End Property

Public Sub SetUpCommand()
    Set pCommand = SqlCommand
End Sub


Public Sub AddParameter(pName As String, pType As DataTypeEnum, pDirection As ParameterDirectionEnum, pValue As Variant)
    Dim param As New ADODB.Parameter
    Set param = pCommand.CreateParameter(pName, pType, pDirection)
    param.Value = pValue
    pCommand.Parameters.Append param
End Sub

Public Sub AddParameterWithSize(pName As String, pType As DataTypeEnum, pDirection As ParameterDirectionEnum, pValue As Variant, pSize As Long)
    Dim param As New ADODB.Parameter
    Set param = pCommand.CreateParameter(pName, pType, pDirection)
    param.Value = pValue
    param.Size = pSize
    pCommand.Parameters.Append param
End Sub

Private Property Get SqlConnection() As ADODB.Connection
          Const sProcedure As String = mc_sClass & ".SqlConnection"
         On Error GoTo ErrHandler
         Dim pConnection As ADODB.Connection

         If pConnection Is Nothing Then
             Set pConnection = New ADODB.Connection
             pConnection.ConnectionString = m_sConnectionString
            pConnection.Open
         End If
          
         Set SqlConnection = pConnection
          
       Exit Property
ErrHandler:
        ' Call modLogging.ErrorMessage(sProcedure & ". Line " & Erl, Err.Number, Err.Description)
        Err.Raise number:=Err.number, _
                    Source:=sProcedure & ";" & Err.Source, _
                    Description:=Err.Description

End Property

Private Function SqlCommand() As ADODB.Command
    On Error GoTo SqlCommand_Error

    Dim oCmd As New ADODB.Command
    With oCmd
        Set .ActiveConnection = SqlConnection
        .ActiveConnection.CursorLocation = adUseClient
        
    End With
    
    Set SqlCommand = oCmd
    Exit Function
SqlCommand_Error:
        Err.Raise number:=Err.number, _
                    Source:=sProcedure & ";" & Err.Source, _
                    Description:=Err.Description
End Function

Public Function SelectData(ByVal vsSQL As String, Optional cmdType As CommandTypeEnum) As ADODB.Recordset
    Set pRecordSet = New ADODB.Recordset
    pCommand.CommandText = vsSQL
    pCommand.CommandType = cmdType
    Set pRecordSet = pCommand.Execute
End Function

Public Function ExecuteNonQuery(ByVal vsSQL As String, Optional cmdType As CommandTypeEnum) As Integer
    Dim recordsAffected As Long
    Set pRecordSet = New ADODB.Recordset
    pCommand.CommandText = vsSQL
    pCommand.CommandType = cmdType
    Set pRecordSet = pCommand.Execute(recordsAffected)
    ExecuteNonQuery = recordsAffected
End Function

Public Function GetFirstRecord(ByVal vsSQL As String, Optional cmdType As CommandTypeEnum) As Variant
    SelectData vsSQL, cmdType
    Do While (Not RS.EOF)
        GetFirstRecord = RS.Fields(0)
        Exit Do
    Loop
End Function

Private Sub Class_Terminate()
    Set pCommand = Nothing
End Sub

Public Property Get RS() As ADODB.Recordset

    Set RS = pRecordSet

End Property

Public Property Let RS(ByVal iNewValue As ADODB.Recordset)

    Set pRecordSet = iNewValue

End Property




