Public Class z00DocControl
    'finish

    Dim vLockDocControl As New Object
    Public Function DocControl_Add(ByVal pPrefix As String, ByVal pLength As Integer, ByVal pCalPeriod As String,
      Optional ByVal pCompanyNo As String = "", Optional ByVal pServerName As String = "") As String
        Return DocControl_Add(pPrefix, pLength, pCalPeriod, pCompanyNo, pServerName, "")
    End Function
    Public Function DocControl_Add(ByVal pPrefix As String, ByVal pLength As Integer, ByVal pCalPeriod As String,
       ByVal pCompanyNo As String, ByVal pServerName As String, pFormatMethod As String) As String
        SyncLock vLockDocControl

            DocControl_Add = "" ' Initialize the Return value

            ' Retrieve for the company no connection info
            Dim strSqlConn As String = ""

            If pCompanyNo <> "" And pServerName <> "" Then
                Call cls00Connection.setConnStr(pServerName, pCompanyNo)
                strSqlConn = vpConnStrComp
                If strSqlConn = "" Then Return ""
            End If

            ' Use the current connection info
            If strSqlConn = "" Then
                strSqlConn = vpConnStr
            End If

            Dim strZeros As String, strPrefix As String, strDocMthd As String, strFormatMethod As String, strSeparator As String

            ' Get the Default values for Prefix, Generate Method, Format Method, Separator
            strPrefix = pPrefix
            If cls07Parameter.Parameter_Retrieve("DOC-RUN-METHOD") = "" Then
                strDocMthd = "M"
            Else
                strDocMthd = cls07Parameter.Parameter_Retrieve("DOC-RUN-METHOD")
            End If

            strFormatMethod = cls07Parameter.Parameter_Retrieve("DOC-FORMAT-METHOD")
            If pFormatMethod.Trim <> "" Then
                strFormatMethod = pFormatMethod
            End If

            strSeparator = "-"

            ' Set up the DataReader
            Dim drDocControl As SqlClient.SqlDataReader
            Dim conn As New SqlClient.SqlConnection(strSqlConn)

            Dim calPeriodDate As New Date
            If IsDate(pCalPeriod) Then
                calPeriodDate = CDate(pCalPeriod)
            Else
                calPeriodDate = CDate("01/" & Right(pCalPeriod, 2) & "/" & Left(pCalPeriod, 4))
            End If
            pPrefix = pPrefix & calPeriodDate.Year

            ' Only Keep the Prefix and the year
            drDocControl = cls00Connection.getDataReader("SELECT * FROM m01DocControl WHERE Prefix = '" & cls00Regional.String_Filter(pPrefix) & "'", conn)

            Try
                ' Add new Record if no such prefix
                If drDocControl Is Nothing Then
                    Dim strInsert As String
                    strInsert = "INSERT INTO m01DocControl(Prefix,GenerateMethod,FormatMethod,Separator,Width,Period01,Period02,Period03,Period04,Period05,Period06,Period07,Period08,Period09,Period10,Period11,Period12) VALUES " &
                                "('" & cls00Regional.String_Filter(pPrefix) & "','" & strDocMthd & "','" & strFormatMethod & "','" & strSeparator & "'," & pLength & ",0,0,0,0,0,0,0,0,0,0,0,0)"

                    If cls00Connection.UpdateData(strInsert, strSqlConn) = False Then

                    End If

                    drDocControl = cls00Connection.getDataReader("SELECT * FROM m01DocControl WHERE Prefix = '" & cls00Regional.String_Filter(pPrefix) & "'", conn)
                End If

                If Not drDocControl Is Nothing Then
                    Dim strSqlUpdate As String, setWidth As Integer
                    Dim strSqlCondition As String

                    strSqlCondition = " WHERE Code = " & Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Code"))) & " "

                    strDocMthd = drDocControl.GetString(drDocControl.GetOrdinal("GenerateMethod"))
                    strFormatMethod = drDocControl.GetString(drDocControl.GetOrdinal("FormatMethod"))
                    strSeparator = drDocControl.GetString(drDocControl.GetOrdinal("Separator"))
                    setWidth = Val(GetDrValue(drDocControl, "Width"))

                    strZeros = ""

                    Dim i As Integer
                    If setWidth > 0 Then
                        For i = 1 To setWidth
                            strZeros = strZeros & "0"
                        Next i
                    ElseIf pLength = 0 Then                     ' Use 6 and save it in Doc Control
                        strZeros = "000000"
                        setWidth = 6
                    Else                                        ' Use vLength and save it in Doc Control
                        For i = 1 To pLength
                            strZeros = strZeros & "0"
                        Next i
                        setWidth = pLength
                    End If

                    Select Case strFormatMethod
                        Case "YYYY", "YYMM", "MMYY"
                            Dim strFormat As String = ""
                            strFormat = Format(calPeriodDate, Replace(strFormatMethod, "Y", "y"))
                            strPrefix = strPrefix & strFormat
                            ' Set prefix without period
                        Case "NONE"
                            strPrefix = strPrefix
                        Case Else
                            ' Prefix + Period
                            If IsDate(pCalPeriod) Then
                                If strFormatMethod.Contains("YY") Then
                                    Dim exactFormat = Replace(Replace(strFormatMethod, "Y", "y"), "D", "d")
                                    strPrefix = strPrefix & CDate(pCalPeriod).ToString(exactFormat)
                                Else
                                    strPrefix = strPrefix & CDate(pCalPeriod).ToString("yyyyMM")
                                End If
                            Else
                                strPrefix = strPrefix & pCalPeriod
                            End If
                    End Select

                    ' Prefix + Period + the number of digits
                    Dim intPeriod01 As Integer, intPeriod02 As Integer, intPeriod03 As Integer, intPeriod04 As Integer,
                        intPeriod05 As Integer, intPeriod06 As Integer, intPeriod07 As Integer, intPeriod08 As Integer,
                        intPeriod09 As Integer, intPeriod10 As Integer, intPeriod11 As Integer, intPeriod12 As Integer

                    intPeriod01 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01").ToString))
                    intPeriod02 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period02").ToString))
                    intPeriod03 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period03").ToString))
                    intPeriod04 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period04").ToString))
                    intPeriod05 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period05").ToString))
                    intPeriod06 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period06").ToString))
                    intPeriod07 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period07").ToString))
                    intPeriod08 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period08").ToString))
                    intPeriod09 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period09").ToString))
                    intPeriod10 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period10").ToString))
                    intPeriod11 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period11").ToString))
                    intPeriod12 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period12").ToString))

                    If strDocMthd = "Y" Then     ' Year
                        intPeriod01 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01").ToString)) + 1
                        strPrefix = strPrefix & strSeparator & Format(Val(intPeriod01), strZeros)
                    ElseIf strDocMthd = "C" Then ' Update the running number where LSdocMthd = "C"
                        intPeriod01 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01").ToString)) + 1
                        strPrefix = strPrefix & strSeparator & Format(Val(intPeriod01), strZeros)
                    Else
                        Select Case Val(calPeriodDate.Month)
                            Case 1
                                intPeriod01 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01")).ToString + 1), strZeros)
                            Case 2
                                intPeriod02 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period02")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period02")).ToString + 1), strZeros)
                            Case 3
                                intPeriod03 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period03")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period03")).ToString + 1), strZeros)
                            Case 4
                                intPeriod04 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period04")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period04")).ToString + 1), strZeros)
                            Case 5
                                intPeriod05 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period05")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period05")).ToString + 1), strZeros)
                            Case 6
                                intPeriod06 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period06")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period06")).ToString + 1), strZeros)
                            Case 7
                                intPeriod07 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period07")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period07")).ToString + 1), strZeros)
                            Case 8
                                intPeriod08 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period08")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period08")).ToString + 1), strZeros)
                            Case 9
                                intPeriod09 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period09")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period09")).ToString + 1), strZeros)
                            Case 10
                                intPeriod10 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period10")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period10")).ToString + 1), strZeros)
                            Case 11
                                intPeriod11 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period11")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period11")).ToString + 1), strZeros)
                            Case 12
                                intPeriod12 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period12")).ToString) + 1
                                strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period12")).ToString + 1), strZeros)
                        End Select
                    End If

                    strSqlUpdate = "UPDATE m01DocControl SET Width=" & setWidth & ",Period01=" & Val(intPeriod01) & "," _
                                 & "Period02=" & Val(intPeriod02) & ",Period03=" & Val(intPeriod03) & "," _
                                 & "Period04=" & Val(intPeriod04) & ",Period05=" & Val(intPeriod05) & "," _
                                 & "Period06=" & Val(intPeriod06) & ",Period07=" & Val(intPeriod07) & "," _
                                 & "Period08=" & Val(intPeriod08) & ",Period09=" & Val(intPeriod09) & "," _
                                 & "Period10=" & Val(intPeriod10) & ",Period11=" & Val(intPeriod11) & "," _
                                 & "Period12=" & Val(intPeriod12) & strSqlCondition

                    If cls00Connection.UpdateData(strSqlUpdate, strSqlConn) = False Then

                    End If
                End If

                DocControl_Add = strPrefix ' Return the Doc Prefix to the calling function

                ' Close DataReader and Connection
                drDocControl.Close()
                conn.Close()
            Catch ex As Exception
                Throw ex
            End Try
        End SyncLock
    End Function

    Public Function DocControl_AddWithUniqueChecking(ByVal pKeyTable As String, ByVal pKeyField As String, ByVal pPrefix As String, ByVal pLength As Integer, ByVal pCalPeriod As String, _
            Optional ByVal pCompanyNo As String = "", Optional ByVal pServerName As String = "") As String
        DocControl_AddWithUniqueChecking = ""
        Dim dsTmp As DataSet

        While DocControl_AddWithUniqueChecking = ""
            Dim vDocNo As String = DocControl_Add(pPrefix, pLength, pCalPeriod, pCompanyNo, pServerName)
            dsTmp = cls00Connection.getDataSet("select 1 from " & pKeyTable & " where " & pKeyField & "=N'" & cls00Regional.String_Filter(vDocNo) & "'")
            If RowCount(dsTmp) <= 0 Then DocControl_AddWithUniqueChecking = vDocNo
            dsTmp.Clear()
            dsTmp.Dispose()
        End While
    End Function

    Public Function DocControl_AddWithSeperator(ByVal pPrefix As String, ByVal pLength As Integer, ByVal pCalPeriod As String, ByVal pSeperator As String, _
            Optional ByVal pCompanyNo As String = "", Optional ByVal pServerName As String = "", Optional ByVal pFormatMethod As String = "", Optional ByVal isYYMM As Boolean = False) As String
        DocControl_AddWithSeperator = "" ' Initialize the Return value

        ' Retrieve for the company no connection info
        Dim strSqlConn As String = ""

        If pCompanyNo <> "" And pServerName <> "" Then
            Call cls00Connection.setConnStr(pServerName, pCompanyNo)
            strSqlConn = vpConnStrComp
            If strSqlConn = "" Then Return ""
        End If

        ' Use the current connection info
        If strSqlConn = "" Then
            strSqlConn = vpConnStr
        End If

        Dim strZeros As String, strPrefix As String, strDocMthd As String, strFormatMethod As String, strSeparator As String

        ' Get the Default values for Prefix, Generate Method, Format Method, Separator
        strPrefix = pPrefix
        If cls07Parameter.Parameter_Retrieve("DOC-RUN-METHOD") = "" Then
            strDocMthd = "M"
        Else
            strDocMthd = cls07Parameter.Parameter_Retrieve("DOC-RUN-METHOD")
        End If

        If pFormatMethod = "" Then
            strFormatMethod = cls07Parameter.Parameter_Retrieve("DOC-FORMAT-METHOD")
        Else
            strFormatMethod = pFormatMethod
        End If

        strSeparator = pSeperator

        ' Set up the DataReader
        Dim drDocControl As SqlClient.SqlDataReader
        Dim conn As New SqlClient.SqlConnection(strSqlConn)

        If isYYMM Then
            pPrefix = pPrefix = Strings.Mid(pCalPeriod, 3, 2)
        Else
            pPrefix = pPrefix & pCalPeriod
        End If

        ' Only Keep the Prefix and the year
        drDocControl = cls00Connection.getDataReader("SELECT * FROM m01DocControl WHERE Prefix = '" & cls00Regional.String_Filter(Left(pPrefix, Len(pPrefix) - 2)) & "'", conn)

        Try
            ' Add new Record if no such prefix
            If drDocControl Is Nothing Then
                Dim strInsert As String
                strInsert = "INSERT INTO m01DocControl(Prefix,GenerateMethod,FormatMethod,Separator,Width,Period01,Period02,Period03,Period04,Period05,Period06,Period07,Period08,Period09,Period10,Period11,Period12) VALUES " & _
                            "('" & Left(pPrefix, Len(pPrefix) - 2) & "','" & strDocMthd & "','" & strFormatMethod & "','" & strSeparator & "'," & pLength & ",0,0,0,0,0,0,0,0,0,0,0,0)"

                If cls00Connection.UpdateData(strInsert, strSqlConn) = False Then
                    MsgBox("Fail Adding New Document Control. Please Check Connection")
                End If

                drDocControl = cls00Connection.getDataReader("SELECT * FROM m01DocControl WHERE Prefix = '" & cls00Regional.String_Filter(Left(pPrefix, Len(pPrefix) - 2)) & "'", conn)
            End If

            If Not drDocControl Is Nothing Then
                Dim strSqlUpdate As String, setWidth As Integer
                Dim strSqlCondition As String

                strSqlCondition = " WHERE Code = " & Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Code"))) & " "

                strDocMthd = drDocControl.GetString(drDocControl.GetOrdinal("GenerateMethod"))
                strFormatMethod = drDocControl.GetString(drDocControl.GetOrdinal("FormatMethod"))
                strSeparator = drDocControl.GetString(drDocControl.GetOrdinal("Separator"))
                setWidth = Val(GetDrValue(drDocControl, "Width"))

                strZeros = ""

                Dim i As Integer
                If setWidth > 0 Then
                    For i = 1 To setWidth
                        strZeros = strZeros & "0"
                    Next i
                ElseIf pLength = 0 Then                     ' Use 6 and save it in Doc Control
                    strZeros = "000000"
                    setWidth = 6
                Else                                        ' Use vLength and save it in Doc Control
                    For i = 1 To pLength
                        strZeros = strZeros & "0"
                    Next i
                    setWidth = pLength
                End If

                Select Case strFormatMethod
                    Case "YYYY", "YYMM", "MMYY"
                        Dim strFormat As String = ""
                        strFormat = Format(CDate("01/" & Right(pCalPeriod, 2) & "/" & Left(pCalPeriod, 4)), Replace(strFormatMethod, "Y", "y"))
                        If isYYMM Then
                            strFormat = Strings.Left(strFormat, 4)
                        End If
                        strPrefix = strPrefix & strFormat
                        ' Set prefix without period
                    Case "NONE"
                        strPrefix = strPrefix
                    Case Else
                        ' Prefix + Period
                        strPrefix = strPrefix & pCalPeriod
                End Select

                ' Prefix + Period + the number of digits
                Dim intPeriod01 As Integer, intPeriod02 As Integer, intPeriod03 As Integer, intPeriod04 As Integer, _
                    intPeriod05 As Integer, intPeriod06 As Integer, intPeriod07 As Integer, intPeriod08 As Integer, _
                    intPeriod09 As Integer, intPeriod10 As Integer, intPeriod11 As Integer, intPeriod12 As Integer

                intPeriod01 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01").ToString))
                intPeriod02 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period02").ToString))
                intPeriod03 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period03").ToString))
                intPeriod04 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period04").ToString))
                intPeriod05 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period05").ToString))
                intPeriod06 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period06").ToString))
                intPeriod07 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period07").ToString))
                intPeriod08 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period08").ToString))
                intPeriod09 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period09").ToString))
                intPeriod10 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period10").ToString))
                intPeriod11 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period11").ToString))
                intPeriod12 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period12").ToString))

                If strDocMthd = "Y" Then     ' Year
                    intPeriod01 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01").ToString)) + 1
                    strPrefix = strPrefix & strSeparator & Format(Val(intPeriod01), strZeros)
                ElseIf strDocMthd = "C" Then ' Update the running number where LSdocMthd = "C"
                    intPeriod01 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01").ToString)) + 1
                    strPrefix = strPrefix & strSeparator & Format(Val(intPeriod01), strZeros)
                Else
                    Select Case Val(Right(pCalPeriod, 2))
                        Case 1
                            intPeriod01 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period01")).ToString + 1), strZeros)
                        Case 2
                            intPeriod02 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period02")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period02")).ToString + 1), strZeros)
                        Case 3
                            intPeriod03 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period03")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period03")).ToString + 1), strZeros)
                        Case 4
                            intPeriod04 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period04")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period04")).ToString + 1), strZeros)
                        Case 5
                            intPeriod05 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period05")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period05")).ToString + 1), strZeros)
                        Case 6
                            intPeriod06 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period06")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period06")).ToString + 1), strZeros)
                        Case 7
                            intPeriod07 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period07")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period07")).ToString + 1), strZeros)
                        Case 8
                            intPeriod08 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period08")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period08")).ToString + 1), strZeros)
                        Case 9
                            intPeriod09 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period09")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period09")).ToString + 1), strZeros)
                        Case 10
                            intPeriod10 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period10")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period10")).ToString + 1), strZeros)
                        Case 11
                            intPeriod11 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period11")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period11")).ToString + 1), strZeros)
                        Case 12
                            intPeriod12 = Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period12")).ToString) + 1
                            strPrefix = strPrefix & strSeparator & Format(Val(drDocControl.GetDecimal(drDocControl.GetOrdinal("Period12")).ToString + 1), strZeros)
                    End Select
                End If

                strSqlUpdate = "UPDATE m01DocControl SET Width=" & setWidth & ",Period01=" & Val(intPeriod01) & "," _
                             & "Period02=" & Val(intPeriod02) & ",Period03=" & Val(intPeriod03) & "," _
                             & "Period04=" & Val(intPeriod04) & ",Period05=" & Val(intPeriod05) & "," _
                             & "Period06=" & Val(intPeriod06) & ",Period07=" & Val(intPeriod07) & "," _
                             & "Period08=" & Val(intPeriod08) & ",Period09=" & Val(intPeriod09) & "," _
                             & "Period10=" & Val(intPeriod10) & ",Period11=" & Val(intPeriod11) & "," _
                             & "Period12=" & Val(intPeriod12) & strSqlCondition

                If cls00Connection.UpdateData(strSqlUpdate, strSqlConn) = False Then
                    Throw New Exception("Fail Updating Document Control. Please Check Connection")
                End If
            End If

            DocControl_AddWithSeperator = strPrefix ' Return the Doc Prefix to the calling function

            ' Close DataReader and Connection
            drDocControl.Close()
            conn.Close()
        Catch ex As Exception
            Throw New Exception("<z00DocControl.DocControl_Add> " & ex.Message)
        End Try
    End Function

    'finish
    Public Function DocControl_Add2(ByVal vPrefix As String, ByVal vLength As Integer) As String
        Dim seperator As String = ""
        If vppZClinicType = "SIMPLE1" Then
            seperator = "-"
        Else
            seperator = ""
        End If

        Return DocControl_Add2(vPrefix, vLength, seperator)
    End Function
    Public Function DocControl_AddNew(ByVal prefix As String, ByVal length As Integer, ByVal seperator As String, ByVal month As String)
        Dim res As String = ""
        Using dsTmp As DataSet = cls00Connection.getDataSet("
            SELECT * FROM m01DocControl WHERE Prefix='" & cls00Regional.String_Filter(prefix) & "'")
            If RowCount(dsTmp) > 0 Then
                res = prefix & month & seperator & GetDsValue(dsTmp, "Period" & month).PadLeft(length, "0")
                cls00Connection.UpdateData("UPDATE m01DocControl SET Period" & month & "=" & Val(GetDsValue(dsTmp, "Period" & month)) + 1 & " WHERE Prefix='" & cls00Regional.String_Filter(prefix) & "'")
            Else
                res = prefix & month & seperator & "1".PadLeft(length, "0")
                cls00Connection.UpdateData("
                    INSERT INTO m01DocControl (Prefix,Period01,Period02,Period03,Period04,Period05,Period06,Period07,Period08,Period09,Period10,Period11,Period12)
                    VALUES('" & cls00Regional.String_Filter(prefix) & "',1,1,1,1,1,1,1,1,1,1,1,1)")
                cls00Connection.UpdateData("UPDATE m01DocControl SET Period" & month & "=2 WHERE Prefix='" & cls00Regional.String_Filter(prefix) & "'")
            End If
        End Using
        Return res
    End Function

    Public Function DocControl_Add2(ByVal vPrefix As String, ByVal vLength As Integer, ByVal seperator As String) As String
        Try
            Dim vDs01DocControl As New DataSet
            Dim LSzeros As String
            Dim LSprefix As String, LSdocMthd As String, LSformatMethod As String

            'Get the Default values for Prefix, Generate Method, Format Method, Separator
            LSprefix = vPrefix
            LSdocMthd = "C"
            '[NOTE] This is customized for SBFC only
            If vppZClinicType = "SIMPLE1" Then
                LSformatMethod = "NONE"
            Else
                LSformatMethod = vppDocFormatMethod
            End If

            'Only Keep the Prefix and the year
            vDs01DocControl = cls00Connection.getDataSet("SELECT * FROM m01DocControl WHERE Prefix = '" & cls00Regional.String_Filter(vPrefix) & "'", vpConnStr)

                'Add new Record if no such prefix
                If vDs01DocControl.Tables(0).Rows.Count <= 0 Then
                Dim STRINSERT As String
                STRINSERT = "insert into m01DocControl (Prefix,GenerateMethod,FormatMethod,Separator,Period01,Period02,Period03,Period04,Period05,Period06,Period07,Period08,Period09,Period10,Period11,Period12) values ('" &
                            vPrefix & "','" & LSdocMthd & "','" & LSformatMethod & "','" & seperator & "',0,0,0,0,0,0,0,0,0,0,0,0)"
                If cls00Connection.UpdateData(STRINSERT, vpConnStr) = False Then MsgBox("insert DocControl error.")
                vDs01DocControl.Clear()
                vDs01DocControl = cls00Connection.getDataSet("SELECT * FROM m01DocControl WHERE Prefix = '" & cls00Regional.String_Filter(vPrefix) & "'", vpConnStr)
            End If

            LSdocMthd = vDs01DocControl.Tables(0).Rows(0)!GenerateMethod.ToString
            LSformatMethod = vDs01DocControl.Tables(0).Rows(0)!FormatMethod.ToString
            seperator = vDs01DocControl.Tables(0).Rows(0)!Separator.ToString

            'The number of digit to show at the end
            Dim i As Integer, intWidth As Integer, intPeriod01 As Integer
            LSzeros = ""
            intWidth = Val(vDs01DocControl.Tables(0).Rows(0)!Width.ToString)

            If intWidth > 0 Then      'Use the Width Field in Doc Control
                For i = 1 To intWidth
                    LSzeros = LSzeros & "0"
                Next i
            ElseIf vLength = 0 Then                     'Use 6 and save it in Doc Control
                LSzeros = "000000"
                intWidth = 6
            Else                                        'Use vLength and save it in Doc Control
                For i = 1 To vLength
                    LSzeros = LSzeros & "0"
                Next i
                intWidth = vLength
            End If

            'Prefix + the number of digits
            intPeriod01 = Val(vDs01DocControl.Tables(0).Rows(0)!Period01.ToString) + 1
            If cls00Connection.UpdateData("Update m01DocControl set Width=" & intWidth & ",Period01=" & intPeriod01 & " where code=" & vDs01DocControl.Tables(0).Rows(0)!code.ToString & " ", vpConnStr) = False Then MsgBox("update DocControl error!")

            LSprefix = LSprefix & seperator & Format(Val(Str(intPeriod01)), LSzeros)
            DocControl_Add2 = LSprefix
            vDs01DocControl.Clear()
            vDs01DocControl.Dispose()
        Catch ex As Exception
            Throw ex
            DocControl_Add2 = ""
        End Try
    End Function
    'finish
    Public Function zDocControl_Add2(ByVal vPrefix As String) As String
        Try
            Dim vDs01DocControl As New DataSet

            'Only Keep the Prefix and the year
            vDs01DocControl = cls00Connection.getDataSetZW("SELECT * FROM m01DocControl WHERE Prefix = '" & cls00Regional.String_Filter(vPrefix) & "'")

            'Add new Record if no such prefix
            If vDs01DocControl.Tables(0).Rows.Count <= 0 Then
                Dim STRINSERT As String
                STRINSERT = "insert into m01DocControl (Prefix,GenerateMethod,Period01,Period02,Period03,Period04,Period05,Period06,Period07,Period08,Period09,Period10,Period11,Period12) values ('" & _
                            vPrefix & "','Z',0,0,0,0,0,0,0,0,0,0,0,0)"
                If cls00Connection.UpdateDataZW(STRINSERT) = False Then MsgBox("insert DocControl error.")
                vDs01DocControl.Clear()
                vDs01DocControl = cls00Connection.getDataSetZW("SELECT * FROM m01DocControl WHERE Prefix = '" & cls00Regional.String_Filter(vPrefix) & "'")
            End If

            Dim intPeriod01 As Integer
            intPeriod01 = Val(vDs01DocControl.Tables(0).Rows(0)!Period01.ToString) + 1
            If cls00Connection.UpdateDataZW("Update m01DocControl set Period01=" & intPeriod01 & " where Prefix = '" & cls00Regional.String_Filter(vPrefix) & "'") = False Then MsgBox("update DocControl error!")

            vPrefix = vPrefix & Format(Val(Str(intPeriod01)), "00000")
            zDocControl_Add2 = vPrefix
            vDs01DocControl.Clear()
            vDs01DocControl.Dispose()
        Catch ex As Exception
            Throw ex
            zDocControl_Add2 = ""
        End Try
    End Function
End Class
