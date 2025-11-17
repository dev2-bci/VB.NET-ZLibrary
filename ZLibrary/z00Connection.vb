 
Option Explicit On

Imports System.Data
Imports System.String
Imports System.Data.DataSet
Imports System.Data.SqlClient

Imports MySql.Data.MySqlClient
Public Class z00Connection

    Dim vLockGetDataSet As New Object
    Dim vLockUpdateData As New Object

    ' To establish Connection with the specify Connection String passed in
    Public Sub SqlConnect(ByRef pSqlConn As SqlConnection, ByVal pSqlConStr As String)
        Try
            With pSqlConn
                If .State = ConnectionState.Open Then .Close()
                .ConnectionString = pSqlConStr
                .ConnectionTimeout.Equals(0)
                .Open()
            End With
        Catch ex As Exception
            MsgBox("<z00Connection.SqlConnect> " & ex.Message)
        End Try
    End Sub

    ' Set the Connection String for current connection usage
    Public Sub setConnStr(ByVal pServer As String, ByVal pDatabase As String, ByVal pUserID As String, ByVal pPassword As String)
        vpConnStr = "Persist Security Info=true;" & _
                   "Data Source = " & pServer & ";" & _
                   "Initial Catalog = " & pDatabase & ";" & _
                   "User ID = " & pUserID & ";" & _
                   "Password =" & pPassword & " ;"
    End Sub

    ' Create a new Connection String 
    Public Function setNewConnStr(ByVal pServer As String, ByVal pDatabase As String, ByVal pUserID As String, ByVal pPassword As String) As String
        setNewConnStr = "Persist Security Info=true;" & _
                   "Data Source = " & pServer & ";" & _
                   "Initial Catalog = " & pDatabase & ";" & _
                   "User ID = " & pUserID & ";" & _
                   "Password =" & pPassword & " ;"
    End Function

    ' Set the Connection String for ZWHEELS on current connection usage
    Public Sub setConnStrZW(ByVal pServer As String, ByVal pDatabaseZW As String, ByVal pDatabaseZW88 As String, ByVal pDatabaseZWREP As String, ByVal pUserID As String, ByVal pPassword As String)
        If pDatabaseZW = "" Then
            vpConnStrZW = ""
        Else
            vpConnStrZW = "Persist Security Info=true;" & _
                          "Data Source = " & pServer & ";" & _
                          "Initial Catalog = " & pDatabaseZW & ";" & _
                          "User ID = " & pUserID & ";" & _
                          "Password =" & pPassword & " ;"
        End If

        If pDatabaseZW88 = "" Then
            vpConnStrZW88 = ""
        Else
            vpConnStrZW88 = "Persist Security Info=true;" & _
                            "Data Source = " & pServer & ";" & _
                            "Initial Catalog = " & pDatabaseZW88 & ";" & _
                            "User ID = " & pUserID & ";" & _
                            "Password =" & pPassword & " ;"
        End If

        If pDatabaseZWREP = "" Then
            vpConnStrZWREP = ""
        Else
            vpConnStrZWREP = "Persist Security Info=true;" & _
                            "Data Source = " & pServer & ";" & _
                            "Initial Catalog = " & pDatabaseZWREP & ";" & _
                            "User ID = " & pUserID & ";" & _
                            "Password =" & pPassword & " ;"
        End If

        vpConnStrZMain = "Persist Security Info=true;" & _
                "Data Source = " & pServer & ";" & _
                "Initial Catalog = ZMain;" & _
                "User ID = " & pUserID & ";" & _
                "Password =" & pPassword & " ;"

    End Sub

    Public Function GetConnStrZwheel(ByVal pDatabaseName As String) As String
        Return "Persist Security Info=true;" & _
               "Data Source = " & vpSqlServer & ";" & _
               "Initial Catalog = " & pDatabaseName & ";" & _
               "User ID = " & vpSqlLoginId & ";" & _
               "Password =" & vpSqlPassword & " ;"
    End Function

    Public Function getDataSetZW(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "") As DataSet
        Try
            If pSqlConStr = "" Then pSqlConStr = vpConnStrZW
            getDataSetZW = getDataSet(pSqlStr, pSqlConStr)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function getDataSetZW88(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "") As DataSet
        Try
            If pSqlConStr = "" Then pSqlConStr = vpConnStrZW88
            getDataSetZW88 = getDataSet(pSqlStr, pSqlConStr)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function getDataSetZWRep(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "") As DataSet
        If pSqlConStr = "" Then pSqlConStr = vpConnStrZWREP
        getDataSetZWRep = getDataSet(pSqlStr, pSqlConStr)
    End Function

    Public Function getDataSetZMain(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "") As DataSet
        If pSqlConStr = "" Then pSqlConStr = vpConnStrZMain
        getDataSetZMain = getDataSet(pSqlStr, pSqlConStr)
    End Function

    Public Function UpdateDataZW(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "", Optional ByVal ErrorMsg As String = " UPDATE SQL COMMAND ERROR ! ") As Boolean
        Try
            If pSqlConStr = "" Then pSqlConStr = vpConnStrZW
            UpdateDataZW = UpdateData(pSqlStr, pSqlConStr, ErrorMsg)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function UpdateDataZW88(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "", Optional ByVal ErrorMsg As String = " UPDATE SQL COMMAND ERROR ! ") As Boolean
        Try
            If pSqlConStr = "" Then pSqlConStr = vpConnStrZW88
            UpdateDataZW88 = UpdateData(pSqlStr, pSqlConStr, ErrorMsg)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function UpdateDataZWrep(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "", Optional ByVal ErrorMsg As String = " UPDATE SQL COMMAND ERROR ! ") As Boolean
        If pSqlConStr = "" Then pSqlConStr = vpConnStrZWREP
        UpdateDataZWrep = UpdateData(pSqlStr, pSqlConStr, ErrorMsg)
    End Function
    'check connection to enquiry server and database
    Public Function SQL_Connect_Enq() As Long
        SQL_Connect_Enq = 0
        Dim vpSqlConEnqStr As String, vpSqlEnqServer As String, vpSqlEnqDb As String
        vpSqlConEnqStr = vpConnStr
        vpSqlEnqServer = vpSqlServer
        vpSqlEnqDb = vpSqlDatabase

        If vppZStckEnqServer <> "" And vppZStckEnqDb <> "" Then
            vpSqlEnqServer = vppZStckEnqServer
            vpSqlEnqDb = vppZStckEnqDb
        End If

        vpSqlConEnqStr = cls00Connection.setNewConnStr(vpSqlEnqServer, vpSqlEnqDb, vpSqlLoginId, vpSqlPassword)
        Dim CONN As New SqlClient.SqlConnection(vpSqlConEnqStr)

        Try
            CONN.Open()
        Catch ex As SqlClient.SqlException
            If ex.Number = 53 Then
                Call MsgBox("Cannot connect to Enquiry Server " & vpSqlEnqServer & " !!" & Chr(13) & _
               "Please check your System Parameter setting", vbCritical)
                SQL_Connect_Enq = Err.Number
            End If
            If ex.Number = 4060 Then
                Call MsgBox("Cannot connect to Enquiry DateBase " & vpSqlEnqDb & " !!" & Chr(13) & _
                 "Please check your System Parameter setting", vbCritical)
                SQL_Connect_Enq = Err.Number
            End If
        Finally
            CONN.Close()
            CONN.Dispose()
        End Try

    End Function
    'check connection to Report server and database
    Public Function SQL_Connect_Rpt() As Long
        SQL_Connect_Rpt = 0
        Dim vpSqlConRptStr As String, vpSqlRptServer As String, vpSqlRptDb As String
        vpSqlConRptStr = vpConnStr
        vpSqlRptServer = vpSqlServer
        vpSqlRptDb = vpSqlDatabase

        If vppZStckRptServer <> "" And vppZStckRptDb <> "" Then
            vpSqlRptServer = vppZStckRptServer
            vpSqlRptDb = vppZStckRptDb
        End If

        vpSqlConRptStr = cls00Connection.setNewConnStr(vpSqlRptServer, vpSqlRptDb, vpSqlLoginId, vpSqlPassword)
        Dim CONN As New SqlClient.SqlConnection(vpSqlConRptStr)

        Try
            CONN.Open()
        Catch ex As SqlClient.SqlException
            If ex.Number = 53 Then
                Call MsgBox("Cannot connect to Report Server " & vpSqlRptServer & " !!" & Chr(13) & _
                 "Please check your System Parameter setting", vbCritical)
                SQL_Connect_Rpt = Err.Number
            End If
            If ex.Number = 4060 Then
                Call MsgBox("Cannot connect to Report DataBase " & vpSqlRptDb & " !!" & Chr(13) & _
                "Please check your System Parameter setting", vbCritical)
                SQL_Connect_Rpt = Err.Number
            End If
        Finally
            CONN.Close()
            CONN.Dispose()
        End Try
    End Function
    ' Set the Connection String by Company Number for other than current connection usage
    Public Sub setConnStr(ByVal pSqlServer As String, ByVal pCompanyNo As String)
        Dim dr As SqlDataReader
        Dim strSql As String = " SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' "
        'Dim conn As SqlConnection = New SqlConnection(strConn)
        Dim conn As SqlConnection = New SqlConnection(vpConnStrZMain)

        Try
            dr = Me.getDataReader(strSql, conn) ' Retrieve data through function that returns DataReader
            If dr Is Nothing = False Then
                vpConnStrComp = "Persist Security Info=true;" &
                               "Data Source=" & dr.GetString(dr.GetOrdinal("ServerName")) & ";" &
                               "Initial Catalog=" & dr.GetString(dr.GetOrdinal("ZADataBase")) & ";" &
                               "User ID=" & dr.GetString(dr.GetOrdinal("SQLLoginID")) & ";" &
                               "Password=" & dr.GetString(dr.GetOrdinal("SQLLoginPWD"))
                vpSqlDatabaseComp = dr.GetString(dr.GetOrdinal("ZADataBase"))
                dr.Close() ' Close DataReader
            Else
                vpConnStrComp = ""
                vpSqlDatabaseComp = ""
                Throw New Exception("Cannot find Company No [" & pCompanyNo & "]")
            End If
        Catch ex As Exception
            Throw ex
        Finally
            conn.Close() ' Close Connection
        End Try
    End Sub
    ' Set the Connection String by Company Number for other than current connection usage
    Public Function setConnStrReturn(ByVal pSqlServer As String, ByVal pCompanyNo As String) As String
        Try
            setConnStrReturn = ""
            Dim strConn As String
            Dim dr As SqlDataReader
            Dim strSql As String = " SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' "

            'strConn = "Persist Security Info=true;" & _
            '          "Data Source=" & pSqlServer & ";" & _
            '          "Initial Catalog=ZMain;" & _
            '          "User ID=sa;" & _
            '          "Password="

            'Dim conn As SqlConnection = New SqlConnection(strConn
            Dim conn As SqlConnection = New SqlConnection(vpConnStrZMain)
            dr = Me.getDataReader(strSql, conn) ' Retrieve data through function that returns DataReader

            If dr Is Nothing = False Then
                setConnStrReturn = "Persist Security Info=true;" &
                               "Data Source=" & dr.GetString(dr.GetOrdinal("ServerName")) & ";" &
                               "Initial Catalog=" & dr.GetString(dr.GetOrdinal("ZADataBase")) & ";" &
                               "User ID=" & dr.GetString(dr.GetOrdinal("SQLLoginID")) & ";" &
                               "Password=" & dr.GetString(dr.GetOrdinal("SQLLoginPWD"))
                dr.Close() ' Close DataReader
            Else
                setConnStrReturn = ""

            End If
            conn.Close() ' Close Connection
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function getDataSet(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "") As DataSet
        SyncLock vLockGetDataSet
            Try
                If pSqlConStr = "" Then pSqlConStr = vpConnStr

                Dim ds As New DataSet()
                If pSqlConStr.Trim = "" Then
                    getDataSet = ds
                    Exit Function
                End If

                ds.Clear()

                Dim conn As New SqlConnection(pSqlConStr)
                conn.Open() ' Establish Connection

                Dim adp As New SqlDataAdapter(pSqlStr, conn)
                adp.SelectCommand.CommandTimeout = 0

                ' Fill data into DataSet
                adp.Fill(ds)

                ' Close Connection
                conn.Close()
                conn.Dispose()
                adp.Dispose()
                ' Clear Connection and Adapter


                getDataSet = ds

                ds.Dispose()
            Catch ex As Exception
                Throw ex
            End Try
        End SyncLock
    End Function

    Public Function getDataSet(ByVal pStrSql As String, ByVal pPara As Hashtable) As DataSet
        getDataSet = New DataSet
        Try
            Return getDataSet(pStrSql, pPara, vpConnStr)
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function getDataSet(ByVal pStrSql As String, ByVal pPara As Hashtable, connStr As String) As DataSet
        getDataSet = New DataSet
        Try
            Using conn As New SqlConnection(connStr)
                Using cmd As New SqlCommand(pStrSql, conn)
                    If pPara IsNot Nothing Then
                        For Each ele As DictionaryEntry In pPara
                            cmd.Parameters.Add(ele.Key, ele.Value)
                        Next
                    End If

                    Using adp As New SqlDataAdapter()
                        adp.SelectCommand = cmd

                        adp.Fill(getDataSet)
                    End Using
                End Using
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function getDataReader(ByVal pSqlStr As String, ByVal pConn As SqlClient.SqlConnection) As SqlDataReader
        getDataReader = Nothing

        Try
            If pConn.State = ConnectionState.Open Then pConn.Close()

            Dim cmd As New SqlCommand(pSqlStr, pConn)
            pConn.Open() ' Establish Connection

            Dim dr As SqlDataReader = cmd.ExecuteReader ' Execute Query and set the data into DataReader

            If dr.Read = True And dr.HasRows Then
                Return dr
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function UpdateData(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "", Optional ByVal ErrorMsg As String = " UPDATE SQL COMMAND ERROR ! ") As Boolean
        SyncLock vLockUpdateData
            If pSqlConStr = "" Then pSqlConStr = vpConnStr
            UpdateData = False
            Dim cmd As SqlCommand = New SqlCommand()

            Try
                Dim conn As New SqlConnection(pSqlConStr)
                conn.Open() ' Establish Connection

                cmd.Connection = conn
                cmd.CommandText = pSqlStr
                cmd.CommandType = CommandType.Text
                cmd.CommandTimeout = 0

                cmd.ExecuteNonQuery() ' Execute Query

                UpdateData = True

                conn.Close() ' Close Connection

                ' Dispose the Connection and CommandQuery
                conn = Nothing
                cmd = Nothing

            Catch ex As Exception
                Throw ex
            End Try
        End SyncLock
    End Function

    Public Function UpdateData(ByVal pSqlStr As String, ByRef pRowsAffect As Integer, Optional ByVal pSqlConStr As String = "", Optional ByVal ErrorMsg As String = " UPDATE SQL COMMAND ERROR ! ") As Boolean
        Try
            If pSqlConStr = "" Then pSqlConStr = vpConnStr
            UpdateData = False
            Dim cmd As SqlCommand = New SqlCommand()

            Dim conn As New SqlConnection(pSqlConStr)
            conn.Open() ' Establish Connection
            pRowsAffect = 0
            cmd.Connection = conn
            cmd.CommandText = pSqlStr
            cmd.CommandType = CommandType.Text
            pRowsAffect = cmd.ExecuteNonQuery() ' Execute Query

            UpdateData = True

            conn.Close() ' Close Connection

            ' Dispose the Connection and CommandQuery
            conn = Nothing
            cmd = Nothing
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function UpdateData(ByVal pStrSql As String, ByVal pPara As Hashtable, ByVal pTable As String, ByVal pSqlConStr As String) As Boolean
        UpdateData = False
        Try
            Using conn As New SqlConnection(pSqlConStr)
                Using cmd As New SqlCommand(pStrSql, conn)
                    cmd.Connection.Open()
                    If pPara IsNot Nothing Then
                        For Each ele As DictionaryEntry In pPara
                            Dim column As String = ele.Key.ToString().Replace("@", "")
                            Using ds As DataSet = getDataSet("SELECT * FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = '" & pTable & "' AND COLUMN_NAME = '" & column & "' ", pSqlConStr)
                                Dim dataType As String = GetDsValue(ds, "DATA_TYPE")
                                Select Case dataType.ToLower()
                                    Case "nvarchar"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.NVarChar)).Value = Left(ele.Value, pGetFieldLength(ds, column))
                                    Case "varchar"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.VarChar)).Value = Left(ele.Value, pGetFieldLength(ds, column))
                                    Case "text"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Text)).Value = ele.Value
                                    Case "ntext"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.NText)).Value = ele.Value
                                    Case "char"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Char)).Value = Left(ele.Value, pGetFieldLength(ds, column))
                                    Case "nchar"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.NChar)).Value = Left(ele.Value, pGetFieldLength(ds, column))

                                    Case "decimal"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Decimal)).Value = ele.Value
                                    Case "float"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Float)).Value = ele.Value
                                    Case "real"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Real)).Value = ele.Value
                                    Case "int"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Int)).Value = ele.Value
                                    Case "bigint"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.BigInt)).Value = ele.Value
                                    Case "smallint"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.SmallInt)).Value = ele.Value
                                    Case "money"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Money)).Value = ele.Value
                                    Case "smallmoney"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.SmallMoney)).Value = ele.Value
                                    Case "tinyint"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.TinyInt)).Value = ele.Value
                                    Case "bit"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Bit)).Value = ele.Value
                                    Case "varbinary"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.VarBinary)).Value = Convert.FromBase64String(ele.Value.Replace("data:image/jpeg;base64,", String.Empty))
                                    Case "datetime"
                                        If IsDate(ele.Value) Then
                                            cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.DateTime)).Value = CDate(ele.Value)
                                        Else
                                            cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.DateTime)).Value = DBNull.Value
                                        End If

                                    Case Else
                                        cmd.Parameters.AddWithValue("@" & column, ele.Value)
                                End Select
                            End Using
                        Next
                    End If

                    Dim result As Integer = cmd.ExecuteNonQuery()
                    If result <> -1 Then
                        UpdateData = True
                    End If
                    cmd.Connection.Close()
                End Using
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function UpdateData(ByVal pStrSql As String, ByVal pPara As Hashtable, ByVal pTable As String) As Boolean
        UpdateData = False
        Try
            Using conn As New SqlConnection(vpConnStr)
                Using cmd As New SqlCommand(pStrSql, conn)
                    cmd.Connection.Open()
                    If pPara IsNot Nothing Then
                        For Each ele As DictionaryEntry In pPara
                            Dim column As String = ele.Key.ToString().Replace("@", "")
                            Using ds As DataSet = getDataSet("SELECT * FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = '" & pTable & "' AND COLUMN_NAME = '" & column & "' ", vpConnStr)
                                Dim dataType As String = GetDsValue(ds, "DATA_TYPE")
                                Select Case dataType.ToLower()
                                    Case "nvarchar"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.NVarChar)).Value = Left(ele.Value, pGetFieldLength(ds, column))
                                    Case "varchar"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.VarChar)).Value = Left(ele.Value, pGetFieldLength(ds, column))
                                    Case "text"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Text)).Value = ele.Value
                                    Case "ntext"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.NText)).Value = ele.Value
                                    Case "char"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Char)).Value = Left(ele.Value, pGetFieldLength(ds, column))
                                    Case "nchar"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.NChar)).Value = Left(ele.Value, pGetFieldLength(ds, column))

                                    Case "decimal"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Decimal)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "float"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Float)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "real"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Real)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "int"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Int)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "bigint"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.BigInt)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "smallint"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.SmallInt)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "money"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Money)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "smallmoney"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.SmallMoney)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "tinyint"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.TinyInt)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "bit"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.Bit)).Value = If(ele.Value.Equals(""), 0, ele.Value)
                                    Case "varbinary"
                                        cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.VarBinary)).Value = Convert.FromBase64String(ele.Value.Replace("data:image/jpeg;base64,", String.Empty))
                                    Case "datetime"
                                        If IsDate(ele.Value) Then
                                            cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.DateTime)).Value = CDate(ele.Value)
                                        Else
                                            cmd.Parameters.Add(New SqlParameter("@" & column, SqlDbType.DateTime)).Value = DBNull.Value
                                        End If

                                    Case Else
                                        cmd.Parameters.AddWithValue("@" & column, ele.Value)
                                End Select
                            End Using
                        Next
                    End If

                    Dim result As Integer = cmd.ExecuteNonQuery()
                    If result <> -1 Then
                        UpdateData = True
                    End If
                    cmd.Connection.Close()
                End Using
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function ZADataBase(ByVal pCompanyNo As String) As String
        Dim strConStr As String
        Dim vDsTemp As New DataSet
        ZADataBase = ""
        'strConStr = "Provider=SQLOLEDB.1;" & _
        '                "Persist Security Info=true;" & _
        '                "Data Source=" & vpSqlServer & ";" & _
        '                "Initial Catalog=ZMain;" & _
        '                "User ID=sa;" & _
        '                "Password="
        'vDsTemp = cls00Connection.getDataSet("SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' ", strConStr)
        vDsTemp = cls00Connection.getDataSet("SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' ", vpConnStrZMain)

        If vDsTemp.Tables(0).Rows.Count > 0 Then
            ZADataBase = vDsTemp.Tables(0).Rows(0)!ZADataBase.ToString
        End If

        vDsTemp.Clear() : vDsTemp.Dispose()
    End Function

    Public Function GetDataBaseFromNo(ByVal pCompanyNo As String) As String
        Dim strConStr As String
        Dim vDsTemp As New DataSet
        GetDataBaseFromNo = ""
        'strConStr = "Persist Security Info=true;" & _
        '                  "Data Source=" & vpSqlServer & ";" & _
        '                  "Initial Catalog=ZMain;" & _
        '                  "User ID=sa;" & _
        '                  "Password="

        'vDsTemp = cls00Connection.getDataSet("SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' ", strConStr)
        vDsTemp = cls00Connection.getDataSet("SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' ", vpConnStrZMain)
        If vDsTemp.Tables(0).Rows.Count > 0 Then
            GetDataBaseFromNo = vDsTemp.Tables(0).Rows(0)!ZADataBase.ToString
        End If

        vDsTemp.Clear() : vDsTemp.Dispose()
    End Function

    Public Function GetDataBaseZWFromNo(ByVal pCompanyNo As String) As String
        '[jiancheng] 20130405 ST201304-051
        Dim strConStr As String
        Dim vDsTemp As New DataSet
        GetDataBaseZWFromNo = ""
        'strConStr = "Persist Security Info=true;" & _
        '                  "Data Source=" & vpSqlServer & ";" & _
        '                  "Initial Catalog=ZMain;" & _
        '                  "User ID=sa;" & _
        '                  "Password="

        'vDsTemp = cls00Connection.getDataSet("SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' ", strConStr)
        vDsTemp = cls00Connection.getDataSet("SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' ", vpConnStrZMain)

        If vDsTemp.Tables(0).Rows.Count > 0 Then
            GetDataBaseZWFromNo = vDsTemp.Tables(0).Rows(0)!ZWDatabaseMain.ToString
        End If

        vDsTemp.Clear() : vDsTemp.Dispose()
    End Function

    Public Function GetDataBaseZW88FromNo(ByVal pCompanyNo As String) As String
        '[jiancheng] 20130405 ST201304-051
        Dim strConStr As String
        Dim vDsTemp As New DataSet
        GetDataBaseZW88FromNo = ""
        'strConStr = "Persist Security Info=true;" & _
        '                  "Data Source=" & vpSqlServer & ";" & _
        '                  "Initial Catalog=ZMain;" & _
        '                  "User ID=sa;" & _
        '                  "Password="

        'vDsTemp = cls00Connection.getDataSet("SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' ", strConStr)
        vDsTemp = cls00Connection.getDataSet("SELECT * FROM ZSoft WHERE CompanyNo = '" & cls00Regional.String_Filter(pCompanyNo) & "' ", vpConnStrZMain)

        If vDsTemp.Tables(0).Rows.Count > 0 Then
            GetDataBaseZW88FromNo = vDsTemp.Tables(0).Rows(0)!ZWDatabaseSupport.ToString
        End If

        vDsTemp.Clear() : vDsTemp.Dispose()
    End Function

    Public Function UpdateDataZWFromNo(ByVal pSqlStr As String, Optional ByVal pSqlConStr As String = "", Optional ByVal ErrorMsg As String = " UPDATE SQL COMMAND ERROR ! ") As Boolean
        '[CHRISTIAN] 20130622 ST201306-000094
        UpdateDataZWFromNo = False
        Try
            Dim vCompanyNo As String, vConnStrZW As String = ""

            If vppZHPLinkVTYN.Contains(";") Then
                vCompanyNo = vppZHPLinkVTYN.Substring(vppZHPLinkVTYN.IndexOf(";") + 1)
                If vCompanyNo <> "" Then
                    Dim DatabaseZW As String, DatabaseZW88 As String
                    DatabaseZW = GetDataBaseZWFromNo(vCompanyNo)
                    DatabaseZW88 = GetDataBaseZW88FromNo(vCompanyNo)

                    If DatabaseZW <> "" Then vConnStrZW = setNewConnStr(vpSqlServer, DatabaseZW, vpSqlLoginId, vpSqlPassword)
                    pSqlConStr = vConnStrZW
                End If
            End If

            If pSqlConStr = "" Then pSqlConStr = vpConnStrZW
            UpdateDataZWFromNo = UpdateData(pSqlStr, pSqlConStr, ErrorMsg)
        Catch ex As Exception
            MsgBox("<z00Connection.setConnStrZW> " & ex.Message)
        End Try
    End Function

    Public Function Sp_getDataTable(ByVal pSqlStr As String) As DataTable
        Dim DicPara As New Dictionary(Of String, Object), Dtbl As New DataTable
        DicPara.Add("VarChar#@SQLCOMMAND", pSqlStr)
        Dtbl = cls00SPF.ExecuteProc("sp00_Exec_SqlCommand", DicPara)
        DicPara.Clear() : DicPara = Nothing
        Sp_getDataTable = Dtbl
    End Function

    Public Function Sp_ExecSql(ByVal pSqlStr As String, Optional ByVal ConnStr As String = "") As Integer
        If ConnStr = "" Then ConnStr = vpConnStr
        Dim DicPara As New Dictionary(Of String, Object), EffectCount As Integer = 0
        DicPara.Add("VarChar#@SQLCOMMAND", pSqlStr)
        EffectCount = cls00SPF.ExecuteProcCount("sp00_Exec_SqlCommand", DicPara, ConnStr)
        DicPara.Clear() : DicPara = Nothing
        Sp_ExecSql = EffectCount
    End Function

    '[SEN] 20131109

    ' Set the Connection String for current connection usage
    Public Sub setConnStrMysql()
        Try
            vpSqlServerMySQL = cls07Parameter.Parameter_Retrieve("WEB_ENQ_SERVER")
            vpSqlLoginIdMySQL = cls07Parameter.Parameter_Retrieve("WEB_ENQ_MYSQL_USERID").ToLower & ""
            vpSqlPasswordMySQL = cls07Parameter.Parameter_Retrieve("WEB_ENQ_MYSQL_PASSWORD")
            vpSqlDatabaseMySQL = cls07Parameter.Parameter_Retrieve("WEB_ENQ_MYSQL_DATABASE").ToLower & ""
            vpSqlPortMySQL = cls07Parameter.Parameter_Retrieve("WEB_ENQ_MYSQL_PORT")

            vpConnStrMySQL = "Server= '" & vpSqlServerMySQL & "'; Database= '" & vpSqlDatabaseMySQL & "'; Uid= '" & vpSqlLoginIdMySQL & "' ;Pwd= '" & vpSqlPasswordMySQL & "' ; Port ='" & vpSqlPortMySQL & "' ; Persist Security Info=True;Allow Zero Datetime=True"

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function setConnStrMysql(ByVal pServer As String, ByVal pLogin As String, ByVal pPassword As String, ByVal pDatabase As String, ByVal pPort As String) As String
        setConnStrMysql = ""
        Try
            vpSqlServerMySQL = pServer
            vpSqlLoginIdMySQL = pLogin.ToLower
            vpSqlPasswordMySQL = pPassword
            vpSqlDatabaseMySQL = pDatabase.ToLower
            vpSqlPortMySQL = pPort

            vpConnStrMySQL = "Server= '" & vpSqlServerMySQL & "'; Database= '" & vpSqlDatabaseMySQL & "'; Uid= '" & vpSqlLoginIdMySQL & "' ;Pwd= '" & vpSqlPasswordMySQL & "' ; Port ='" & vpSqlPortMySQL & "' ; Persist Security Info=True;Allow Zero Datetime=True"
            setConnStrMysql = vpConnStrMySQL
        Catch ex As Exception
            setConnStrMysql()
        End Try
    End Function

    Public Sub setConnStrMysqlWebEnquiry()
        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m07WebSolutionSetup")
        If RowCount(dsTmp) <= 0 Then
            vpConnStrMySQL = ""
            Exit Sub
        End If

        vpSqlServerMySQL = GetDsValue(dsTmp, "DataServer")
        vpSqlLoginIdMySQL = GetDsValue(dsTmp, "DataServerUName").ToLower & ""
        vpSqlPasswordMySQL = GetDsValue(dsTmp, "DataServerPass")
        vpSqlDatabaseMySQL = GetDsValue(dsTmp, "DataServerData").ToLower & ""
        vpSqlPortMySQL = GetDsValue(dsTmp, "DataServerPort")

        vpConnStrMySQL = "Server= '" & vpSqlServerMySQL & "'; Database= '" & vpSqlDatabaseMySQL & "'; Uid= '" & vpSqlLoginIdMySQL & "' ;Pwd= '" & vpSqlPasswordMySQL & "' ; Port ='" & vpSqlPortMySQL & "' ; Persist Security Info=True;Allow Zero Datetime=True"

    End Sub

    Public Function fTestConnection() As Boolean
        fTestConnection = True
        Try
            Dim connMySQL As New MySqlConnection(vpConnStrMySQL)
            connMySQL.Open()
            connMySQL.Clone()
            connMySQL.Dispose()
        Catch ex As Exception
            fTestConnection = False
        End Try
    End Function

    Public Function mySqlUpdate(ByVal sql As String, ByVal Connstr As String, Optional ByRef vRecordsEffect As Integer = 0) As Boolean
        Try
            mySqlUpdate = False
            Dim Conn As New MySqlConnection(Connstr)
            Conn.Open()
            Dim MySqlCommand = New MySqlCommand(sql, Conn)
            vRecordsEffect = MySqlCommand.ExecuteNonQuery()
            mySqlUpdate = True
            Conn.Close()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function setFtpServerConn() As Boolean
        setFtpServerConn = False

        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m07TabletWebSetup")
        If RowCount(dsTmp) <= 0 Then
            vpConnStrFTP = ""
            Exit Function
        End If

        vpSqlServerFTP = GetDsValue(dsTmp, "TabletFTPServer")
        vpSqlLoginIdFTP = GetDsValue(dsTmp, "TabletFTPUser")
        vpSqlPasswordFTP = GetDsValue(dsTmp, "TabletFTPPw")
        vpSqlPortFTP = GetDsValue(dsTmp, "TabletFTPPort")

        vppFtpTabletZServicePath = GetDsValue(dsTmp, "TabletEnqServicePath")
        vppFtpTabletRentalPath = GetDsValue(dsTmp, "RentalPath")
        vppFtpTabletAccountPath = GetDsValue(dsTmp, "AccountPath")
        vppFtpTabletZVTPath = GetDsValue(dsTmp, "TabletEnqVTPath")
        vppRentalItemStatusPath = GetDsValue(dsTmp, "RentalItemStatusPath")
        vppRentalItemStatusUrl = GetDsValue(dsTmp, "RentalItemStatusUrl")

        vpConnStrFTP = "ftp://" & vpSqlServerFTP & ":" & vpSqlPortFTP & "/"
        setFtpServerConn = True
    End Function

    Public Function setConnStrMysqlTabletWeb() As Boolean
        setConnStrMysqlTabletWeb = False

        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m07TabletWebSetup")
        If RowCount(dsTmp) <= 0 Then
            vpConnStrMySQL = ""
            Exit Function
        End If

        vpSqlServerMySQL = GetDsValue(dsTmp, "TabletEnqServer")
        vpSqlLoginIdMySQL = GetDsValue(dsTmp, "TabletEnqMySqlUserID")
        vpSqlPasswordMySQL = GetDsValue(dsTmp, "TabletEnqMySqlPassword")
        vpSqlDatabaseMySQL = GetDsValue(dsTmp, "TabletEnqMySqlDatabase")
        vpSqlPortMySQL = GetDsValue(dsTmp, "TabletEnqMySqlPort")

        vpConnStrMySQL = "Server= '" & vpSqlServerMySQL & "'; Database= '" & vpSqlDatabaseMySQL & "'; Uid= '" & vpSqlLoginIdMySQL & "' ;Pwd= '" & vpSqlPasswordMySQL & "' ; Port ='" & vpSqlPortMySQL & "' ; Persist Security Info=True;Allow Zero Datetime=True"
        setConnStrMysqlTabletWeb = True
    End Function

    Public Function setConnStrMysqlPos() As Boolean
        setConnStrMysqlPos = False

        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m18FoodSoldierSetup")
        If RowCount(dsTmp) <= 0 Then
            vpConnStrMySQL = ""
            Exit Function
        End If

        vpSqlServerMySQL = GetDsValue(dsTmp, "FoodSoldierMySqlServer")
        vpSqlLoginIdMySQL = GetDsValue(dsTmp, "FoodSoldierMySqlUserID")
        vpSqlPasswordMySQL = GetDsValue(dsTmp, "FoodSoldierMySqlPassword")
        vpSqlDatabaseMySQL = GetDsValue(dsTmp, "FoodSoldierMySqlDatabase")
        vpSqlPortMySQL = GetDsValue(dsTmp, "FoodSoldierMySqlPort")

        vpConnStrMySQL = "Server= '" & vpSqlServerMySQL & "'; Database= '" & vpSqlDatabaseMySQL & "'; Uid= '" & vpSqlLoginIdMySQL & "' ;Pwd= '" & vpSqlPasswordMySQL & "' ; Port ='" & vpSqlPortMySQL & "' ; Persist Security Info=True;Allow Zero Datetime=True"
        setConnStrMysqlPos = True
    End Function

    Public Function UpdateDataMySQL(ByVal pSqlStr As String, ByVal pSqlConStr As String, Optional ByVal ErrorMsg As String = " UPDATE SQL COMMAND ERROR ! ") As Boolean
        UpdateDataMySQL = False

        Try
            Dim connMySQL As New MySqlConnection(pSqlConStr)
            connMySQL.Open()

            Dim cmdSql As MySqlCommand = connMySQL.CreateCommand() : cmdSql.CommandText = pSqlStr
            cmdSql.ExecuteNonQuery() ' Execute Query

            UpdateDataMySQL = True

            connMySQL.Close() ' Close Connection

            ' Dispose the Connection and CommandQuery
            connMySQL = Nothing
            If UpdateDataMySQL = False Then MsgBox(ErrorMsg)
        Catch ex As Exception
            MsgBox("<z00Connection.UpdateData> " & ex.Message)
        End Try
    End Function

    Public Function getDataSetMySQL(ByVal pSqlStrMySQL As String, Optional ByVal pSqlConStrMySQL As String = "") As DataSet
        If pSqlConStrMySQL = "" Then pSqlConStrMySQL = vpConnStrMySQL
        Dim ds As New DataSet()

        ds.Clear()
        Try
            'Dim connMySQL As New MySqlConnection(vpConnStrMySQL)
            Dim connMySQL As New MySqlConnection(pSqlConStrMySQL)
            connMySQL.Open()

            Dim adp As New MySqlDataAdapter(pSqlStrMySQL, connMySQL)
            ' Fill data into DataSet
            adp.Fill(ds)

            ' Close Connection
            connMySQL.Close()
            connMySQL.Dispose()

            adp.Dispose()

        Catch ex As Exception
            MsgBox("<z00Connection.getDataSetMySQL> " & ex.Message)
        End Try

        getDataSetMySQL = ds
        ds.Dispose()
    End Function

    Public Function GetDataRowValue(ByVal pRow As DataRow(), ByVal pField As String) As Object
        Try
            GetDataRowValue = GetDataRowValue(pRow, pField, 0)
        Catch ex As Exception
            Throw New Exception("<z00Connnection.GetDataRowValue> " & ex.Message)
        End Try
    End Function

    Public Function GetDataRowValue(ByVal pRow As DataRow(), ByVal pField As String, ByVal pIndex As Integer) As Object
        GetDataRowValue = Nothing
        Try
            If pRow.Count > pIndex Then
                GetDataRowValue = pRow(pIndex).Item(pField)
            End If
        Catch ex As Exception
            Throw New Exception("<z00Connnection.GetDataRowValue> " & ex.Message)
        End Try
    End Function
End Class
