Imports System.Management
Imports MySql.Data.MySqlClient

Public Class z07Maintain

    Public Function EventLog_Insert(
         ByVal vStaffID As String,
         ByVal vModule As String,
         ByVal vDocRef As String,
         ByVal vAction As String,
         ByVal vLogDate As String,
         ByVal vAmount As Double,
         ByVal vBaseValue As Double,
         ByVal vBaseGSTValue As Double,
         ByVal vCustCode As String,
         ByVal vComments As String,
         Optional ByVal vSOURCESQLID As String = "") As Boolean
        Try
            EventLog_Insert = False
            Dim strSql As String = ("INSERT INTO m07EventLog (StaffID,Module,DocRef,Action,LogDate,ComputerName," &
                "Serial,Amount,BaseValue,BaseGSTValue,CustCode,Comments,SOURCESQLID) " &
                "VALUES ('" & cls00Regional.String_Filter(vStaffID) & "', " &
                "'" & cls00Regional.String_Filter(vModule) & "', " &
                "'" & cls00Regional.String_Filter(vDocRef) & "', " &
                "'" & cls00Regional.String_Filter(vAction) & "', " &
                "CONVERT(DateTime,'" & vLogDate & "',103), " &
                "'" & cls00Regional.String_Filter(Strings.Left(My.Computer.Name.ToString, 20)) & "'," &
                "'" & Get_DiskSerial("C") & "'," &
                Val(vAmount) & "," & Val(vBaseValue) & "," & Val(vBaseGSTValue) & "," &
                "N'" & cls00Regional.String_Filter(vCustCode) & "',N'" & Strings.Left(cls00Regional.String_Filter(vComments), cls00DbSchema.m00Fieldsize("m07EventLog", "Comments")) & "','" & cls00Regional.String_Filter(vSOURCESQLID) & "') ")

            If cls00Connection.UpdateData(strSql) = False Then Exit Function
            EventLog_Insert = True
        Catch ex As Exception
            Throw ex
            EventLog_Insert = False
        End Try
    End Function

    ''' <summary>
    ''' Check with the field exist from table
    ''' </summary>
    ''' <param name="pHTPara"></param>
    ''' <returns></returns>
    Public Function EventLog_Insert(ByVal pHTPara As Hashtable) As Boolean
        EventLog_Insert = False
        Try
            Dim ht As New Hashtable

            For Each para As DictionaryEntry In pHTPara
                Using ds As DataSet = cls00Connection.getDataSet("SELECT * FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'm07EventLog' AND COLUMN_NAME = '" & para.Key & "' ")
                    If RowCount(ds) > 0 Then
                        ht.Add(para.Key, para.Value)
                    End If
                End Using
            Next

            Dim column As String = ""
            Dim value As String = ""
            For Each ele As DictionaryEntry In ht
                column = column & ele.Key & ","
                value = value & "@" & ele.Key & ","
            Next

            column = column & " LogDate "
            value = value & " GETDATE() "

            Dim strSql As String = "INSERT INTO m07EventLog (" & column & ") VALUES (" & value & ")"

            EventLog_Insert = cls00Connection.UpdateData(strSql, ht, "m07EventLog")
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub LoginLog_Insert()
        Dim strSql As String = ("INSERT INTO m03LoginLog (StaffID,UserName,LoginDate,ComputerName,OSVersion,MacAddress,HDDSerial , IPAddress , HdCpuId , HdMthId ) " &
                                "VALUES ('" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                "'" & cls00Regional.String_Filter(Strings.Left(vpStaffName, 25)) & "', " &
                                "GetDate(), " &
                                "'" & cls00Regional.String_Filter(Strings.Left(My.Computer.Name.ToString, 50)) & "', " &
                                "'" & cls00Regional.String_Filter(Strings.Left(My.Computer.Info.OSFullName, 50)) & "', " &
                                "'" & cls00Regional.String_Filter(Strings.Left(GetMacAddress(), 50)) & "'," &
                                "'" & Get_DiskSerial("C") & "' , '" & cls00Regional.String_Filter(Strings.Left(getIP_Address(), 50)) &
                                "' , '" & cls00Regional.String_Filter(Strings.Left(getCPU_ID(), 50)) & "' , '" &
                                cls00Regional.String_Filter(Strings.Left(getMotherBoardID(), 50)) & "') ")

        If cls00Connection.UpdateData(strSql) = False Then Exit Sub
    End Sub

    Public Function ErrorLog_Insert( _
         ByVal vModule As String, _
         ByVal vErrNumb As Decimal, _
         ByVal vErrDesc As String, _
         ByVal vFunction As String, _
         ByVal vKeyField As String) As Boolean
        Try
            ErrorLog_Insert = False
            Dim strSql As String = ("INSERT INTO m01Error (Module,ErrNumb,ErrDesc,[Function],KeyField,StaffID,ErrDate) " &
                "VALUES ('" & cls00Regional.String_Filter(Strings.Left(vModule, 200)) & "', " &
                "" & Val(vErrNumb) & ", " &
                "'" & cls00Regional.String_Filter(vErrDesc) & "', " &
                "'" & cls00Regional.String_Filter(Strings.Left(vFunction, 200)) & "', " &
                "'" & cls00Regional.String_Filter(Strings.Left(vKeyField, 200)) & "', " &
                "'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, 25)) & "', " &
                "getDate()) ")

            If cls00Connection.UpdateData(strSql) = False Then Exit Function
            ErrorLog_Insert = True
        Catch ex As Exception
            Throw ex
            ErrorLog_Insert = False
        End Try
    End Function

    Public Function ErrorLog_Insert(
         ByVal vErrorMsg As String, _
         ByVal vStackTrace As String) As Boolean
        Try
            ErrorLog_Insert = False
            Dim strSql As String = ("INSERT INTO m07ErrorLog (LogDate,LogStaff,ErrorMessage,StackTrace) " & _
                "VALUES (GetDate(), " & _
                "'" & cls00Regional.String_Filter(Strings.Left(vpStaffId, 25)) & "', " & _
                "'" & cls00Regional.String_Filter(Strings.Left(vErrorMsg, 200)) & "', " & _
                "'" & cls00Regional.String_Filter(Strings.Left(vStackTrace, 4000)) & "') ")

            If cls00Connection.UpdateData(strSql) = False Then Exit Function
            ErrorLog_Insert = True
        Catch ex As Exception
            MsgBox("<z07Maintain.ErrorLog_Insert> " & ex.Message)
            ErrorLog_Insert = False
        End Try
    End Function

    Public Function Get_DiskSerial(ByVal vDriveLetter As String) As String
        Try
            Dim strSerial As String = ""
            Dim FSO As New Scripting.FileSystemObject()
            Dim vDrive As Scripting.Drive
            For Each vDrive In FSO.Drives
                If vDrive.DriveLetter = vDriveLetter Then
                    If vDrive.IsReady Then
                        strSerial = vDrive.SerialNumber
                    Else
                        Throw New Exception("Drive C:\ is Not Available!")
                    End If
                End If
            Next vDrive
            Get_DiskSerial = strSerial
        Catch ex As Exception
            Throw ex
            Get_DiskSerial = ""
        End Try
    End Function

    Public Function GetMacAddress()
        Dim nics() As System.Net.NetworkInformation.NetworkInterface = System.Net.NetworkInformation.NetworkInterface.GetAllNetworkInterfaces
        Return nics(0).GetPhysicalAddress.ToString
    End Function

    Private Function getCPU_ID() As String
        getCPU_ID = ""
        Try
            Using mc As ManagementClass = New ManagementClass("Win32_Processor")
                Using moc As ManagementObjectCollection = mc.GetInstances()
                    For Each mo As ManagementObject In moc
                        getCPU_ID = mo.Properties("ProcessorId").Value.ToString()
                    Next
                End Using
            End Using
        Catch ex As Exception
        End Try
        Return getCPU_ID
    End Function

    Private Function getIP_Address() As String
        getIP_Address = ""
        Try
            getIP_Address = Net.Dns.GetHostByName(My.Computer.Name).AddressList(0).ToString()
        Catch ex As Exception
        End Try
        Return getIP_Address
    End Function

    Private Function getMotherBoardID() As String
        getMotherBoardID = ""
        Try
            Dim scope As New ManagementScope("\\" & Environment.MachineName & "\root\cimv2")
            scope.Connect()
            Using wmiClass As New ManagementObject(scope, New ManagementPath("Win32_BaseBoard.Tag=""Base Board"""), New ObjectGetOptions())
                getMotherBoardID = wmiClass.Properties("SerialNumber").Value.ToString()
                End Using
        Catch ex As Exception

        End Try
        Return getMotherBoardID
    End Function


    Public Function ScheduleAction(ByVal vSchNo As String, vCurrentDate As Date) As Date
        ScheduleAction = Nothing
        If IsDate(vCurrentDate) = False Then Exit Function
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("select * from m07schedule where SCHNO='" & cls00Regional.String_Filter(vSchNo) & "'  and status='P' ")
        If RowCount(ds) > 0 Then
            Dim HH As Double = IIf(Split(GetDsValue(ds, "TIMESTART"), ":")(0) > 24, 0, Split(GetDsValue(ds, "TIMESTART"), ":")(0))
            Dim mm As Double = IIf(Split(GetDsValue(ds, "TIMESTART"), ":")(1) > 59, 0, Split(GetDsValue(ds, "TIMESTART"), ":")(1))
            Dim StartDate As Date = DateSerial(CDate(GetDsValue(ds, "STARTDate")).Year, CDate(GetDsValue(ds, "STARTDate")).Month, CDate(GetDsValue(ds, "STARTDate")).Day).AddHours(HH).AddMinutes(mm)
            Dim eHH As Double = IIf(Split(GetDsValue(ds, "TIMEend"), ":")(0) > 24, 0, Split(GetDsValue(ds, "TIMEend"), ":")(0))
            Dim emm As Double = IIf(Split(GetDsValue(ds, "TIMEend"), ":")(1) > 59, 0, Split(GetDsValue(ds, "TIMEend"), ":")(1))
            Dim EndDate As Date = DateSerial(CDate(GetDsValue(ds, "EndDate")).Year, CDate(GetDsValue(ds, "EndDate")).Month, CDate(GetDsValue(ds, "EndDate")).Day).AddHours(eHH).AddMinutes(emm)
            If vCurrentDate > EndDate Then
                Exit Function
            End If
            If vCurrentDate <= StartDate Then
                ScheduleAction = StartDate
                Exit Function
            End If

            If vCurrentDate > StartDate Then

                Select Case UCase(GetDsValue(ds, "FREQ"))
                    Case "DAILY"
                        Dim xNext As Date = StartDate
                        Do While xNext <= EndDate
                            If vCurrentDate <= xNext Then
                                ScheduleAction = xNext
                                Exit Function
                            End If
                            xNext = xNext.AddDays(Val(GetDsValue(ds, "days")))
                        Loop
                    Case "WEEKLY"
                        Dim Monday As Boolean = IIf(GetDsValue(ds, "days").Substring(0, 1) = "Y", True, False)
                        Dim Tuesday As Boolean = IIf(GetDsValue(ds, "days").Substring(1, 1) = "Y", True, False)
                        Dim Wednesday As Boolean = IIf(GetDsValue(ds, "days").Substring(2, 1) = "Y", True, False)
                        Dim Thursday As Boolean = IIf(GetDsValue(ds, "days").Substring(3, 1) = "Y", True, False)
                        Dim Friday As Boolean = IIf(GetDsValue(ds, "days").Substring(4, 1) = "Y", True, False)
                        Dim Saturday As Boolean = IIf(GetDsValue(ds, "days").Substring(5, 1) = "Y", True, False)
                        Dim Sunday As Boolean = IIf(GetDsValue(ds, "days").Substring(6, 1) = "Y", True, False)

                        Dim xNext As Date = StartDate
                        Do While xNext <= EndDate
                            If xNext.DayOfWeek = DayOfWeek.Monday And Monday = True Then
                                If vCurrentDate <= xNext Then
                                    ScheduleAction = xNext
                                    Exit Function
                                End If
                            End If
                            If xNext.DayOfWeek = DayOfWeek.Tuesday And Tuesday = True Then
                                If vCurrentDate <= xNext Then
                                    ScheduleAction = xNext
                                    Exit Function
                                End If
                            End If
                            If xNext.DayOfWeek = DayOfWeek.Wednesday And Wednesday = True Then
                                If vCurrentDate <= xNext Then
                                    ScheduleAction = xNext
                                    Exit Function
                                End If
                            End If
                            If xNext.DayOfWeek = DayOfWeek.Thursday And Thursday = True Then
                                If vCurrentDate <= xNext Then
                                    ScheduleAction = xNext
                                    Exit Function
                                End If
                            End If
                            If xNext.DayOfWeek = DayOfWeek.Friday And Friday = True Then
                                If vCurrentDate <= xNext Then
                                    ScheduleAction = xNext
                                    Exit Function
                                End If
                            End If
                            If xNext.DayOfWeek = DayOfWeek.Saturday And Saturday = True Then
                                If vCurrentDate <= xNext Then
                                    ScheduleAction = xNext
                                    Exit Function
                                End If
                            End If
                            If xNext.DayOfWeek = DayOfWeek.Sunday And Sunday = True Then
                                If vCurrentDate <= xNext Then
                                    ScheduleAction = xNext
                                    Exit Function
                                End If
                            End If
                            xNext = xNext.AddDays(1)
                        Loop
                    Case "MONTHLY"
                        Dim xNext As Date = StartDate
                        Do While xNext <= EndDate
                            If vCurrentDate <= xNext Then
                                ScheduleAction = xNext
                                Exit Function
                            End If
                            xNext = xNext.AddMonths(Val(GetDsValue(ds, "days")))
                        Loop
                End Select

            End If

        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function TestConnectionTablet(ByVal pConnstr As String) As Boolean
        TestConnectionTablet = False
        cls00Connection.setConnStrMysqlTabletWeb()
        Dim connMySQL As New MySqlConnection(pConnstr)
        connMySQL.Open()
        TestConnectionTablet = True
    End Function

    Public Function UpdateWebTablet(ByVal sql As String, ByVal Connstr As String, Optional ByRef vRecordsEffect As Integer = 0) As Boolean
        UpdateWebTablet = False
        Dim Conn As New MySqlConnection(Connstr)
        Conn.Open()
        Dim MySqlCommand = New MySqlCommand(sql, Conn)
        vRecordsEffect = MySqlCommand.ExecuteNonQuery()
        UpdateWebTablet = True
        Conn.Close()
    End Function

End Class
