Imports System.Data.SqlClient

Public Class z00DbSchema
    'Field Size Finder function
    '[RAGU] 20130603 [ST201305-000144] 
    Public Function m00Fieldsize(ByVal tableName As String, ByVal fieldName As String) As Int32
        On Error GoTo ErrorHandle
        m00Fieldsize = 0

        If vpConnStr = "" Then Return 0
        Dim vDstemp As DataSet
        Dim dataTypeSize As Integer
        Dim dataType As String
        dataType = 0

        'Schema Colletor
        vDstemp = cls00Connection.getDataSet("SELECT DATA_TYPE,CHARACTER_MAXIMUM_LENGTH,CHARACTER_OCTET_LENGTH,NUMERIC_PRECISION,NUMERIC_SCALE from INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='" + tableName + "' AND COLUMN_NAME = '" + fieldName + "'", )

        'Field Data Type and Size  Finder
        If vDstemp.Tables(0).Rows.Count <> 0 Then
            dataType = GetDsValue(vDstemp, "DATA_TYPE") ' Data Type Finder

            'Field Size Finder
            If (dataType = "binary" Or dataType = "char" Or dataType = "image" Or dataType = "nchar" Or dataType = "ntext" Or dataType = "text" Or dataType = "varbinary" Or dataType = "varchar" Or dataType = "xml") Then
                dataTypeSize = GetDsValue(vDstemp, "CHARACTER_MAXIMUM_LENGTH")
            ElseIf (dataType = "bigint" Or dataType = "decimal" Or dataType = "float" Or dataType = "int" Or dataType = "money" Or dataType = "numeric" Or dataType = "real" Or dataType = "" Or dataType = "smallint" Or dataType = "smallmoney" Or dataType = "tinyint") Then
                dataTypeSize = Val(GetDsValue(vDstemp, "NUMERIC_PRECISION")) + Val(GetDsValue(vDstemp, "NUMERIC_SCALE"))
            ElseIf (dataType = "datetime") Then
                dataTypeSize = 10
            ElseIf (dataType = "bit") Then
                dataTypeSize = 1
            End If
        End If
        'If Field Size -1 means Set Max Length og the Field Size
        dataTypeSize = Val(GetDsValue(vDstemp, "CHARACTER_MAXIMUM_LENGTH"))
        If (dataTypeSize = -1 Or dataTypeSize = 0) Then
            m00Fieldsize = 32767 'Return Max Length
        Else
            m00Fieldsize = dataTypeSize 'Return Actual Length
        End If

        vDstemp.Clear()
        vDstemp.Dispose()
        Exit Function

ErrorHandle:
        If Err.Number <> 0 Then
            MsgBox("Error occurred in m00Fieldsize " & Err.Description)
        End If
    End Function
    

    Public Function m00FieldsizeZW(ByVal tableName As String, ByVal fieldName As String) As Int32
        On Error GoTo ErrorHandle
        m00FieldsizeZW = 0

        If vpConnStr = "" Then Return 0
        Dim vDstemp As DataSet
        Dim dataTypeSize As Integer
        Dim dataType As String
        dataType = 0

        'Schema Colletor
        vDstemp = cls00Connection.getDataSet("SELECT DATA_TYPE,CHARACTER_MAXIMUM_LENGTH,CHARACTER_OCTET_LENGTH,NUMERIC_PRECISION,NUMERIC_SCALE from INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='" + tableName + "' AND COLUMN_NAME = '" + fieldName + "'", vpConnStrZW)

        'Field Data Type Finder
        If vDstemp.Tables(0).Rows.Count > 0 Then
            dataType = GetDsValue(vDstemp, "DATA_TYPE")
        End If

        'Field Size Finder
        If (dataType = "binary" Or dataType = "char" Or dataType = "image" Or dataType = "nchar" Or dataType = "ntext" Or dataType = "text" Or dataType = "varbinary" Or dataType = "varchar" Or dataType = "xml") Then
            dataTypeSize = GetDsValue(vDstemp, "CHARACTER_MAXIMUM_LENGTH")
        ElseIf (dataType = "bigint" Or dataType = "decimal" Or dataType = "float" Or dataType = "int" Or dataType = "money" Or dataType = "numeric" Or dataType = "real" Or dataType = "" Or dataType = "smallint" Or dataType = "smallmoney" Or dataType = "tinyint") Then
            dataTypeSize = Val(GetDsValue(vDstemp, "NUMERIC_PRECISION")) + Val(GetDsValue(vDstemp, "NUMERIC_SCALE"))
        ElseIf (dataType = "datetime") Then
            dataTypeSize = 10
        ElseIf (dataType = "bit") Then
            dataTypeSize = 1
        End If

        'If Field Size -1 means Set Max Length og the Field Size
        dataTypeSize = Val(GetDsValue(vDstemp, "CHARACTER_MAXIMUM_LENGTH"))
        If (dataTypeSize = -1 Or dataTypeSize = 0) Then
            m00FieldsizeZW = 32767 'Return Max Length
        Else
            m00FieldsizeZW = dataTypeSize 'Return Actual Length
        End If

        vDstemp.Clear()
        vDstemp.Dispose()
        Exit Function

ErrorHandle:
        If Err.Number <> 0 Then
            Throw New Exception("Error occurred in m00Fieldsize " & Err.Description)
        End If
    End Function


    Public Function m00FieldsizeZW88(ByVal tableName As String, ByVal fieldName As String) As Int32
        On Error GoTo ErrorHandle
        m00FieldsizeZW88 = 0

        If vpConnStr = "" Then Return 0
        Dim vDstemp As DataSet
        Dim dataTypeSize As Integer
        Dim dataType As String
        dataType = 0

        'Schema Colletor
        vDstemp = cls00Connection.getDataSet("SELECT DATA_TYPE,CHARACTER_MAXIMUM_LENGTH,CHARACTER_OCTET_LENGTH,NUMERIC_PRECISION,NUMERIC_SCALE from INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME='" + tableName + "' AND COLUMN_NAME = '" + fieldName + "'", vpConnStrZW88)

        'Field Data Type Finder
        If vDstemp.Tables(0).Rows.Count > 0 Then
            dataType = GetDsValue(vDstemp, "DATA_TYPE")
        End If

        'Field Size Finder
        If (dataType = "binary" Or dataType = "char" Or dataType = "image" Or dataType = "nchar" Or dataType = "ntext" Or dataType = "text" Or dataType = "varbinary" Or dataType = "varchar" Or dataType = "xml") Then
            dataTypeSize = GetDsValue(vDstemp, "CHARACTER_MAXIMUM_LENGTH")
        ElseIf (dataType = "bigint" Or dataType = "decimal" Or dataType = "float" Or dataType = "int" Or dataType = "money" Or dataType = "numeric" Or dataType = "real" Or dataType = "" Or dataType = "smallint" Or dataType = "smallmoney" Or dataType = "tinyint") Then
            dataTypeSize = Val(GetDsValue(vDstemp, "NUMERIC_PRECISION")) + Val(GetDsValue(vDstemp, "NUMERIC_SCALE"))
        ElseIf (dataType = "datetime") Then
            dataTypeSize = 10
        ElseIf (dataType = "bit") Then
            dataTypeSize = 1
        End If

        'If Field Size -1 means Set Max Length og the Field Size
        dataTypeSize = Val(GetDsValue(vDstemp, "CHARACTER_MAXIMUM_LENGTH"))
        If (dataTypeSize = -1 Or dataTypeSize = 0) Then
            m00FieldsizeZW88 = 32767 'Return Max Length
        Else
            m00FieldsizeZW88 = dataTypeSize 'Return Actual Length
        End If

        vDstemp.Clear()
        vDstemp.Dispose()
        Exit Function

ErrorHandle:
        If Err.Number <> 0 Then
            MsgBox("Error occurred in m00Fieldsize " & Err.Description)
        End If
    End Function

End Class
