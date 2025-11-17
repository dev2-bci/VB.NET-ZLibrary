'Written by CHENGWENKAI
Imports System.Data.SqlClient

Public Class z00StoredProcedureFunction
    Public Function ExecuteProc(ByVal StoredProcedureName As String, ByVal DictionaryList As Dictionary(Of String, Object)) As DataTable
        'USE MANUAL
        '        Dim DicPara As New Dictionary(Of String, Object), Dtbl As New DataTable
        '        DicPara.Add("VarChar#@stockid", GetDsValue(dsTemp, "StockID"))
        '        Dtbl = cls00SPF.ExecuteProc("sp14_OnOrder_Recal", DicPara)
        '        DicPara.Clear() : DicPara = Nothing

        'Create a command object
        Dim SqlConnection As New SqlConnection
        Call cls00Connection.SqlConnect(SqlConnection, vpConnStr)
        Dim SqlCommand As SqlCommand = SqlConnection.CreateCommand
        SqlCommand.CommandType = CommandType.StoredProcedure
        SqlCommand.CommandTimeout = 0
        SqlCommand.CommandText = StoredProcedureName

        For Each vkeys In DictionaryList.Keys
            Dim Parameter As New SqlParameter
            'Create a new parameter
            Parameter = SqlCommand.CreateParameter()
            Select Case Split(vkeys, "#", , CompareMethod.Binary)(0)
                Case "VarChar"
                    Parameter.SqlDbType = SqlDbType.NVarChar
                Case "Decimal"
                    Parameter.SqlDbType = SqlDbType.Decimal
                Case "DateTime"
                    Parameter.SqlDbType = SqlDbType.DateTime
                Case "Bit"
                    Parameter.SqlDbType = SqlDbType.Bit
            End Select
            'Set our parm properties
            Parameter.ParameterName = Split(vkeys, "#", , CompareMethod.Binary)(1)
            'Set our parm Value
            Parameter.Value = DictionaryList.Item(vkeys)
            'Add parameter to our command
            SqlCommand.Parameters.Add(Parameter)
        Next
        'for example
        'SqlCommand.Parameters.Add(New SqlParameter("@stockid", SqlDbType.NVarChar))
        'SqlCommand.Parameters("@stockid").Value = stockid

        Dim Dr As SqlDataReader = Nothing
        Dim Dt As New DataTable
        Dr = SqlCommand.ExecuteReader
        If Not Dr Is Nothing Then
            Dt.Load(Dr)
        End If
        ExecuteProc = Dt
        'Cleanup
        SqlConnection.Close()
    End Function

    Public Function ExecuteProcCount(ByVal StoredProcedureName As String, ByVal DictionaryList As Dictionary(Of String, Object), Optional ByVal ConnStr As String = "") As Integer
        'USE MANUAL
        '        Dim DicPara As New Dictionary(Of String, Object), vCount As Integer
        '        DicPara.Add("VarChar#@stockid", GetDsValue(dsTemp, "StockID"))
        '        vCount = cls00SPF.ExecuteProcCount("sp14_OnOrder_Recal", DicPara)
        '        DicPara.Clear() : DicPara = Nothing

        'Create a command object
        If ConnStr = "" Then ConnStr = vpConnStr
        Dim SqlConnection As New SqlConnection
        Call cls00Connection.SqlConnect(SqlConnection, ConnStr)
        Dim SqlCommand As SqlCommand = SqlConnection.CreateCommand
        SqlCommand.CommandType = CommandType.StoredProcedure
        SqlCommand.CommandTimeout = 0
        SqlCommand.CommandText = StoredProcedureName

        For Each vkeys In DictionaryList.Keys
            Dim Parameter As New SqlParameter
            'Create a new parameter
            Parameter = SqlCommand.CreateParameter()
            Select Case Split(vkeys, "#", , CompareMethod.Binary)(0)
                Case "VarChar"
                    Parameter.SqlDbType = SqlDbType.NVarChar
                Case "Decimal"
                    Parameter.SqlDbType = SqlDbType.Decimal
                Case "DateTime"
                    Parameter.SqlDbType = SqlDbType.DateTime
                Case "Bit"
                    Parameter.SqlDbType = SqlDbType.Bit
            End Select
            'Set our parm properties
            Parameter.ParameterName = Split(vkeys, "#", , CompareMethod.Binary)(1)
            'Set our parm Value
            Parameter.Value = DictionaryList.Item(vkeys)
            'Add parameter to our command
            SqlCommand.Parameters.Add(Parameter)
        Next
        'for example
        'SqlCommand.Parameters.Add(New SqlParameter("@stockid", SqlDbType.NVarChar))
        'SqlCommand.Parameters("@stockid").Value = stockid
        ExecuteProcCount = SqlCommand.ExecuteNonQuery
        'Cleanup
        SqlConnection.Close()
    End Function

    'Public Function ExecuteProc(ByVal StoredProcedureName As String, ByVal ParameterList As ArrayList) As DataTable
    '    'Create a command object
    '    Dim SqlConnection As New SqlConnection
    '    Call cls00Connection.SqlConnect(SqlConnection, vpConnStr)
    '    Dim SqlCommand As SqlCommand = SqlConnection.CreateCommand
    '    SqlCommand.CommandType = CommandType.StoredProcedure
    '    SqlCommand.CommandText = StoredProcedureName
    '    SqlCommand.BeginExecuteNonQuery()

    '    For i = 1 To SqlCommand.Parameters.Count
    '        With SqlCommand.Parameters(i)
    '            Dim Parameter As New SqlParameter
    '            'Create a new parameter
    '            Parameter = SqlCommand.CreateParameter()
    '            'Set our parm properties
    '            Parameter.ParameterName = .ParameterName
    '            Parameter.Direction = .Direction
    '            Parameter.SqlDbType = .SqlDbType
    '            If i <= ParameterList.Count Then
    '                Parameter.Value = IIf(ParameterList.Item(i - 1) Is Nothing, DBNull.Value, ParameterList.Item(i - 1))
    '            Else
    '                Parameter.Value = .Value
    '            End If
    '            'Add parameter to our command
    '            SqlCommand.Parameters.Add(Parameter)
    '        End With
    '    Next i
    '    'for example
    '    'SqlCommand.Parameters.Add(New SqlParameter("@stockid", SqlDbType.NVarChar))
    '    'SqlCommand.Parameters("@stockid").Value = stockid

    '    Dim Dr As SqlDataReader = Nothing
    '    Dim Dt As New DataTable
    '    Dr = SqlCommand.ExecuteReader
    '    If Not Dr Is Nothing Then
    '        Dt.Load(Dr)
    '    End If
    '    ExecuteProc = Dt
    '    'Cleanup
    '    SqlConnection.Close()
    'End Function
End Class
