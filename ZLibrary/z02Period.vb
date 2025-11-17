Public Class z02Period
    'finish
    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0

        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",CalendarPeriod) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 6) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02COA.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Function Period_GRNLOCK(ByVal pCalPeriod As String) As String
        Period_GRNLOCK = ""
        Dim ds As New DataSet
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then Period_GRNLOCK = ds.Tables(0).Rows(0)!GRNLOCK.ToString
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Period_GRNLOCK> " & ex.Message)
        End Try
    End Function
    'finish
    Function Period_GRNLOCKE(ByVal vCalPeriod As String) As String
        Try
            Dim vRsRecordset As New DataSet
            vRsRecordset = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'")
            If RowCount(vRsRecordset) <= 0 Then
                Period_GRNLOCKE = ""
            Else
                Period_GRNLOCKE = GetDsValue(vRsRecordset, "GRNLOCKE")
            End If
            vRsRecordset.Clear()
            vRsRecordset.Dispose()
        Catch ex As Exception
            Period_GRNLOCKE = ""
            MsgBox("<z02Period.Period_GRNLOCKE> " & ex.Message)
        End Try
    End Function

    Function Period_GTNLOCK(ByVal pCalPeriod As String) As String
        Period_GTNLOCK = ""
        Dim ds As New DataSet
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then Period_GTNLOCK = ds.Tables(0).Rows(0)!GTNLock.ToString
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Period_GTNLOCK> " & ex.Message)
        End Try
    End Function
    Function Period_GTNLOCKE(ByVal vCalPeriod As String) As String
        Try
            Dim vDsRecordset As New DataSet
            vDsRecordset = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'")
            If RowCount(vDsRecordset) = 0 Then
                Period_GTNLOCKE = ""
            Else
                Period_GTNLOCKE = GetDsValue(vDsRecordset, "GTNLocke")
            End If
            vDsRecordset.Clear()
            vDsRecordset.Dispose()
        Catch ex As Exception
            Period_GTNLOCKE = ""
            MsgBox("<z02Period.Period_GTNLOCKE> " & ex.Message)
        End Try
    End Function

    Function Period_GSTProcessLock(ByVal vCalPeriod As String) As String
        Try
            Dim vDsRecordset As New DataSet
            vDsRecordset = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'")
            If RowCount(vDsRecordset) = 0 Then
                Period_GSTProcessLock = ""
            Else
                Period_GSTProcessLock = GetDsValue(vDsRecordset, "GSTProcessLock")
            End If
            vDsRecordset.Clear()
            vDsRecordset.Dispose()
        Catch ex As Exception
            Period_GSTProcessLock = ""
            MsgBox("<z02Period.Period_GSTProcessLock> " & ex.Message)
        End Try
    End Function

    Function Period_LOCK(ByVal vCalPeriod As String, ByVal vLockField As String) As String '[CHENGWENKAI]ST201305-145 1042 29052013
        Try
            Dim vDsRecordset As New DataSet
            vDsRecordset = cls00Connection.getDataSet("SELECT " & vLockField & " FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'")
            If RowCount(vDsRecordset) = 0 Then
                Period_LOCK = ""
            Else
                Period_LOCK = GetDsValue(vDsRecordset, vLockField)
            End If
            vDsRecordset.Clear()
            vDsRecordset.Dispose()
        Catch ex As Exception
            Period_LOCK = ""
            MsgBox("<z02Period.Period_LOCK> " & ex.Message)
        End Try
    End Function

    Function Period_GetAccPeriod(ByVal vCalPeriod As String) As String
        Try
            Dim vDsRecordset As New DataSet
            vDsRecordset = cls00Connection.getDataSet("SELECT AccountingPeriod FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'")
            If RowCount(vDsRecordset) = 0 Then
                Period_GetAccPeriod = ""
            Else
                Period_GetAccPeriod = GetDsValue(vDsRecordset, "AccountingPeriod")
            End If
            vDsRecordset.Clear()
            vDsRecordset.Dispose()
        Catch ex As Exception
            Period_GetAccPeriod = ""
            MsgBox("<z02Period.Period_LOCK> " & ex.Message)
        End Try
    End Function
End Class
