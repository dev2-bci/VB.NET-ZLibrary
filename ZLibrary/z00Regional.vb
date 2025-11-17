' Regional stands for Date/Time/Period format and also the Language format used and the Number/String/Currency format for ZSoft system

Option Explicit On


Public Class z00Regional

#Region "PERIOD"
    Function Period_SetNow() As String
        Period_SetNow = ""
        Try
            Period_SetNow = Format(Year(Now()), "0000") & Format(Month(Now()), "00")
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Function

    Function Period_Valid(ByVal vPeriod As String, Optional ByVal vMessage As Boolean = True) As Boolean
        Period_Valid = False

        Try
            If Len(vPeriod) <> 6 Then
                If vMessage = True Then
                    Call MsgBox("Length of Period must be 6!", vbCritical)
                End If
                Period_Valid = False
                Exit Function
            End If

            If Val(Left(vPeriod, 4)) < 1990 Or Val(Left(vPeriod, 4)) > 2050 Then
                If vMessage = True Then
                    Call MsgBox("Period is INVALID!", vbCritical)
                End If
                Period_Valid = False
                Exit Function
            End If

            If Val(Right(vPeriod, 2)) <= 0 Or Val(Right(vPeriod, 2)) >= 25 Then
                If vMessage = True Then
                    Call MsgBox("Period Month must be between 01 to 24!", vbCritical)
                End If
                Period_Valid = False
                Exit Function
            End If

            Period_Valid = True
        Catch ex As Exception
            MsgBox("Error occurred in Period_Valid " & Err.Description)
        End Try
    End Function

    Function Period_ValidNormal(ByVal vPeriod As String, Optional ByVal vMessage As Boolean = True) As Boolean
        Period_ValidNormal = False

        Try
            If Len(vPeriod) <> 6 Then
                If vMessage = True Then
                    Call MsgBox("Length of Period must be 6!", vbCritical)
                End If
                Period_ValidNormal = False
                Exit Function
            End If

            If Val(Left(vPeriod, 4)) < 1990 Or Val(Left(vPeriod, 4)) > 2050 Then
                If vMessage = True Then
                    Call MsgBox("Period is INVALID!", vbCritical)
                End If
                Period_ValidNormal = False
                Exit Function
            End If

            If Val(Right(vPeriod, 2)) <= 0 Or Val(Right(vPeriod, 2)) >= 13 Then
                If vMessage = True Then
                    Call MsgBox("Period Month must be between 01 to 12!", vbCritical)
                End If
                Period_ValidNormal = False
                Exit Function
            End If

            Period_ValidNormal = True
        Catch ex As Exception
            MsgBox("Error occurred in Period_Valid " & Err.Description)
        End Try
    End Function

    Function Period_Calendar(ByVal vDate As Date) As String
        On Error GoTo ErrorHandle
        Period_Calendar = Year(vDate) & Format(Month(vDate), "00")
        Exit Function
ErrorHandle:
        If Err.Number <> 0 Then
            Throw New Exception("Error occurred in Period_Calendar " & Err.Description)
        End If
        Period_Calendar = ""
    End Function

    Function Period_Accounting(ByVal vCalPeriod As String, Optional ByVal vCompanyNo As String = "") As String
        Try
            Period_Accounting = Period_Accounting(vCalPeriod, True, vCompanyNo)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_Accounting(ByVal vCalPeriod As String, ByVal pPrompt As Boolean, Optional ByVal vCompanyNo As String = "") As String
        Period_Accounting = ""

        Try
            ' Retreive the Connection Information by the Company Number
            Dim vSqlConStr As String = ""
            If vCompanyNo <> "" Then
                cls00Connection.setConnStr(vpSqlServer, vCompanyNo)
                vSqlConStr = vpConnStrComp
                If vSqlConStr = "" Then Return ""
            End If

            ' Use the current connection info
            If vSqlConStr = "" Then
                vSqlConStr = vpConnStr
            End If

            Dim vDsRecordset As DataSet
            ' Add in checking for vCompanyNo = "" so that when auto posting
            ' it will not check for vppAccIsCal which is taking m07Parameter.Value from Source 
            If vppAccIsCal = True And vCompanyNo = "" Then
                Period_Accounting = vCalPeriod
                Exit Function
            End If

            vDsRecordset = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'", vSqlConStr)

            If Not vDsRecordset.Tables(0).Rows.Count > 0 Then
                If pPrompt = True Then Call MsgBox("Accountng Period " & vCalPeriod & " NOT FOUND in Period File!")
                Period_Accounting = vCalPeriod
            Else
                Period_Accounting = vDsRecordset.Tables(0).Rows(0)!AccountingPeriod.ToString
            End If

            vDsRecordset.Clear()
            vDsRecordset.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_ZWWOLock(ByVal pCalPeriod As String) As String
        Period_ZWWOLock = ""
        Try

            Using ds As DataSet = cls00Connection.getDataSet("SELECT ZWWOLOCKE FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'")
                If RowCount(ds) > 0 Then
                    Period_ZWWOLock = GetDsValue(ds, "ZWWOLOCKE")
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_ZWWOLockA(ByVal pCalPeriod As String) As String
        Period_ZWWOLockA = ""
        Try

            Using ds As DataSet = cls00Connection.getDataSet("SELECT ZWWOLOCK FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'")
                If RowCount(ds) > 0 Then
                    Period_ZWWOLockA = GetDsValue(ds, "ZWWOLOCK")
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_STCKADJLock(ByVal pCalPeriod As String) As String
        Period_STCKADJLock = ""
        Try

            Using ds As DataSet = cls00Connection.getDataSet("SELECT STCKADJLOCKE FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'")
                If RowCount(ds) > 0 Then
                    Period_STCKADJLock = GetDsValue(ds, "STCKADJLOCKE")
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_STCKADJLockA(ByVal pCalPeriod As String) As String
        Period_STCKADJLockA = ""
        Try

            Using ds As DataSet = cls00Connection.getDataSet("SELECT STCKADJLOCK FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'")
                If RowCount(ds) > 0 Then
                    Period_STCKADJLockA = GetDsValue(ds, "STCKADJLOCK")
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_STCKINLock(ByVal pCalPeriod As String) As String
        Period_STCKINLock = ""
        Try

            Using ds As DataSet = cls00Connection.getDataSet("SELECT STCKINLOCK FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'")
                If RowCount(ds) > 0 Then
                    Period_STCKINLock = GetDsValue(ds, "STCKINLOCK")
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_STCKOUTLock(ByVal pCalPeriod As String) As String
        Period_STCKOUTLock = ""
        Try

            Using ds As DataSet = cls00Connection.getDataSet("SELECT STCKOUTLOCK FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'")
                If RowCount(ds) > 0 Then
                    Period_STCKOUTLock = GetDsValue(ds, "STCKOUTLOCK")
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_ARLock(ByVal pCalPeriod As String) As String
        Period_ARLock = ""

        Dim ds As DataSet
        'If vppAccIsCal = True Then
        '    Period_Accounting = vCalPeriod
        '    Exit Function
        'End If

        Try

            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'")

            If ds.Tables(0).Rows.Count <= 0 Then
                Period_ARLock = ""
            Else
                Period_ARLock = ds.Tables(0).Rows(0)!ARLOCKE.ToString
            End If

            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Function Period_ARLockA(ByVal pCalPeriod As String) As String
        Period_ARLockA = ""
        Dim ds As New DataSet
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then Period_ARLockA = ds.Tables(0).Rows(0)!ARLOCK.ToString
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Period_ARLOCKA> " & ex.Message)
        End Try
    End Function

    Function Period_APLOCK(ByVal pCalPeriod As String) As String
        Period_APLOCK = ""
        Dim ds As New DataSet
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then Period_APLOCK = ds.Tables(0).Rows(0)!APLOCK.ToString
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Period_APLOCK> " & ex.Message)
        End Try
    End Function
    Function Period_APLOCKE(ByVal vCalPeriod As String) As String
        Period_APLOCKE = ""
        Dim ds As DataSet
        'If vppAccIsCal = True Then
        '    Period_Accounting = vCalPeriod
        '    Exit Function
        'End If
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'", vpConnStr)

            If ds.Tables(0).Rows.Count <= 0 Then
                Period_APLOCKE = ""
            Else
                Period_APLOCKE = ds.Tables(0).Rows(0)!APLOCKE.ToString
            End If

            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Period_APLOCKE> " & ex.Message)
        End Try
    End Function

    Function Period_RVLOCK(ByVal pCalPeriod As String) As String
        Period_RVLOCK = ""
        Dim ds As New DataSet
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then Period_RVLOCK = ds.Tables(0).Rows(0)!RVLOCK.ToString
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Function Period_RVBANKLOCK(ByVal pCalPeriod As String) As String
        Period_RVBANKLOCK = ""
        Dim ds As New DataSet
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then Period_RVBANKLOCK = ds.Tables(0).Rows(0)!RVBankLock.ToString
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Function Period_RVLOCKE(ByVal vCalPeriod As String) As String
        Period_RVLOCKE = ""
        Dim ds As New DataSet

        'If vppAccIsCal = True Then
        '    Period_Accounting = vCalPeriod
        '    Exit Function
        'End If
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'", vpConnStr)

            If ds.Tables(0).Rows.Count <= 0 Then
                Period_RVLOCKE = ""
            Else
                Period_RVLOCKE = ds.Tables(0).Rows(0)!RVLOCKE.ToString
            End If

            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_PVLOCK(ByVal pCalPeriod As String) As String
        Period_PVLOCK = ""
        Dim ds As New DataSet
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then Period_PVLOCK = ds.Tables(0).Rows(0)!PVLOCK.ToString
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Period_PVLOCK> " & ex.Message)
        End Try
    End Function
    Function Period_PVBANKLOCK(ByVal pCalPeriod As String) As String
        Period_PVBANKLOCK = ""
        Dim ds As New DataSet
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then Period_PVBANKLOCK = ds.Tables(0).Rows(0)!PVBankLock.ToString
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Period_PVBANKLOCK> " & ex.Message)
        End Try
    End Function
    Function Period_PVLOCKE(ByVal vCalPeriod As String) As String
        Dim ds As DataSet

        'If vppAccIsCal = True Then
        '    Period_Accounting = vCalPeriod
        '    Exit Function
        'End If

        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count <= 0 Then
                Period_PVLOCKE = ""
            Else
                Period_PVLOCKE = ds.Tables(0).Rows(0)!PVLOCKE.ToString
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            Throw ex
            Period_PVLOCKE = ""
        End Try
    End Function

    Function Period_JNLOCK(ByVal pCalPeriod As String) As String
        Period_JNLOCK = ""
        Dim ds As New DataSet
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then Period_JNLOCK = ds.Tables(0).Rows(0)!JNLOCK.ToString
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Period_PVLOCK> " & ex.Message)
        End Try
    End Function
    Function Period_JNLOCKE(ByVal vCalPeriod As String) As String
        Dim ds As DataSet

        'If vppAccIsCal = True Then
        '    Period_Accounting = vCalPeriod
        '    Exit Function
        'End If

        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & vCalPeriod & "'", vpConnStr)
            If ds.Tables(0).Rows.Count <= 0 Then
                Period_JNLOCKE = ""
            Else
                Period_JNLOCKE = ds.Tables(0).Rows(0)!JNLOCKE.ToString
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Period_JNLOCKE> " & ex.Message)
            Period_JNLOCKE = ""
        End Try
    End Function

    Function Period_Current(ByVal vPeriod As String, Optional ByVal vMessage As Boolean = True) As Boolean
        Period_Current = False

        Try
            If Left(vPeriod, 4) <> vppPeriodCurYear Then
                If vMessage = True Then
                    Call MsgBox("GL Period Year " & Left(vPeriod, 4) & " is NOT Current Year " & vppPeriodCurYear, vbCritical)
                End If
                Period_Current = False
                Exit Function
            End If
            Period_Current = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Period_Compare(ByVal vPeriodFrom As String, ByVal vPeriodTo As String) As Boolean
        If vPeriodFrom > vPeriodTo Then
            Call MsgBox("Period To " & vPeriodTo & " > " & vPeriodFrom, vbCritical)
            Period_Compare = False
        Else
            Period_Compare = True
        End If
    End Function

    Function Period_Calendar_Name(ByVal vAccPeriod) As String
        Try
            Dim vDs As New DataSet

            vDs = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE AccountingPeriod = '" & vAccPeriod & "' ORDER BY CalendarPeriod Desc ", vpConnStr)

            If vDs.Tables(0).Rows.Count <= 0 Then
                Period_Calendar_Name = vAccPeriod
            Else
                Period_Calendar_Name = vDs.Tables(0).Rows(0)!CalendarPeriod.ToString
                Dim LScalDate As String
                LScalDate = "01/" & Right(Period_Calendar_Name, 2) & "/" & Left(Period_Calendar_Name, 4)
                If IsDate(LScalDate) Then
                    Period_Calendar_Name = Format(CDate(LScalDate), "MMM yyyy")
                End If
            End If

            vDs.Clear()
            vDs.Dispose()
        Catch ex As Exception
            Throw ex
            Period_Calendar_Name = ""
        End Try
    End Function

    Function Period_CalPeriod_ToName(ByVal pCalPeriod) As String
        Period_CalPeriod_ToName = ""
        If pCalPeriod = "" Then Exit Function

        Try
            Dim strCalDate As String
            strCalDate = "01/" & Right(pCalPeriod, 2) & "/" & Left(pCalPeriod, 4)
            Period_CalPeriod_ToName = Format(CDate(strCalDate), "MMM yyyy")
        Catch ex As Exception
            MsgBox("<z00Regional.Period_Calendar_Name> " & ex.Message)
            Period_CalPeriod_ToName = ""
        End Try
    End Function
#End Region

#Region "DATE TIME"
    Function Date_Valid(ByVal pDate As String, acceptEmpty As Boolean, Optional ByVal pPrompt As String = "") As Boolean
        Date_Valid = True

        If pDate = vpMaskDate And acceptEmpty Then
            Exit Function
        End If

        If IsDate(pDate) Then
            If Val(CDate(pDate).Year) <= 1900 Or Val(CDate(pDate).Year) >= 2099 Then
                Date_Valid = False
            End If
        Else
            Date_Valid = IsDate(pDate)
        End If

        If Date_Valid = False And pPrompt <> "" Then
            MsgBox(pPrompt & " is Invalid!", vbCritical)
        End If
    End Function

    Function Date_Valid(ByVal pDate As String, Optional ByVal pPrompt As String = "") As Boolean
        Return Date_Valid(pDate, True, pPrompt)
    End Function

    Function Date_Mask2Date(ByVal vMaskDate As String) As Date
        Date_Mask2Date = DateSerial(Val(Mid(vMaskDate, 7, 4)), Val(Mid(vMaskDate, 4, 2)), Val(Mid(vMaskDate, 1, 2)))
    End Function

    Function Date_CalDays4Week(ByVal DATEFROM As Date, ByVal DATETO As Date, ByVal pAlternativeSat As Boolean, ByVal lsSat As IList(Of Date), Optional ByVal IncludeWhatDay As String = "1234560", Optional ByVal IncludeHalfDay As Boolean = False, Optional pWorkMethod As String = "WORK DAY", Optional pMonthlyOffDays As Decimal = 0) As Double
        Date_CalDays4Week = 0
        If IsDate(DATEFROM) = False Then Exit Function
        If IsDate(DATETO) = False Then Exit Function
        If DATEFROM > DATETO Then Exit Function
        Dim Add1 As Integer = 0, TotalDays As Double = 0

        If pWorkMethod.Length = 0 Then
            pWorkMethod = "WORK DAY"
        End If

        If pWorkMethod = "WORK DAY" Then
            If IncludeHalfDay = False Then 'IncludeWhatDay  should be "1234560" zero means sunday
                Do While DATEFROM.AddDays(Add1) <> DATETO.AddDays(1)
                    If Not cls17Hr.IsHoliday(DATEFROM.AddDays(Add1)) Then
                        Select Case DATEFROM.AddDays(Add1).DayOfWeek
                            Case 0 'sunday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 1
                            Case 1 'monday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 1
                            Case 2 'tuesday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 1
                            Case 3 'wednesday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 1
                            Case 4 'thursday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 1
                            Case 5 'friday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 1
                            Case 6 'Saturday
                                If lsSat.Contains(DATEFROM.AddDays(Add1)) Or Not pAlternativeSat Then
                                    If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 1
                                End If
                        End Select
                    End If
                    Add1 = Add1 + 1
                Loop
            Else 'IncludeHalfDay  should be "1A2B3C4D5E6F0G" zero means sunday , DECIMAL WORD MEANS WHETHER INCLUDE MORNING ,ENGLISH WORD MEANS WHETHER INCLUDE AFTERNOON  
                Do While DATEFROM.AddDays(Add1) <> DATETO.AddDays(1)
                    If Not cls17Hr.IsHoliday(DATEFROM.AddDays(Add1)) Then
                        Select Case DATEFROM.AddDays(Add1).DayOfWeek
                            Case 0 'sunday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                                If InStr(IncludeWhatDay, "G", CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                            Case 1 'monday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                                If InStr(IncludeWhatDay, "A", CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                            Case 2 'tuesday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                                If InStr(IncludeWhatDay, "B", CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                            Case 3 'wednesday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                                If InStr(IncludeWhatDay, "C", CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                            Case 4 'thursday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                                If InStr(IncludeWhatDay, "D", CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                            Case 5 'friday
                                If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                                If InStr(IncludeWhatDay, "E", CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                            Case 6 'Saturday
                                If lsSat.Contains(DATEFROM.AddDays(Add1)) Or Not pAlternativeSat Then
                                    If InStr(IncludeWhatDay, Int(Val(DATEFROM.AddDays(Add1).DayOfWeek)).ToString, CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                                    If InStr(IncludeWhatDay, "F", CompareMethod.Binary) > 0 Then TotalDays = TotalDays + 0.5
                                End If
                        End Select
                    End If
                    Add1 = Add1 + 1
                Loop
            End If
        Else
            TotalDays = DateDiff(DateInterval.Day, DATEFROM, DATETO) - pMonthlyOffDays + 1
        End If
        Date_CalDays4Week = TotalDays
    End Function

#End Region

#Region "STRING"

    Public Sub String_Highlight(ByVal pObject As System.Object)
        pObject.Forms.SendKeys.Send("^{END}")
        pObject.Forms.SendKeys.Send("+{HOME}")
    End Sub

    Function String_CharSQL(ByVal pStr As String) As String
        ' Convert into a SQL char type with surrounding single quote 'pStr'
        pStr = String_Filter(pStr)
        pStr = "'" & pStr & "'"
        String_CharSQL = pStr
    End Function

    Public Function String_Filter(ByVal vString As String) As String
        String_Filter = vString
        Try
            Dim tString As String
            Dim x As Integer
            tString = ""
            If InStr(vString, "'") <> 0 Then
                For x = 1 To Len(vString)
                    tString = tString & Mid(vString, x, 1)
                    If Mid(vString, x, 1) = "'" Then tString = tString & "'"
                Next
                String_Filter = tString
            Else
                String_Filter = vString
            End If
            Exit Function
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function String_Filter_ForLabel_SpecialCharacters(ByVal vString As String) As String
        Dim tString As String
        Dim x As Integer
        tString = ""
        If InStr(vString, "&") <> 0 Then
            For x = 1 To Len(vString)
                tString = tString & Mid(vString, x, 1)
                If Mid(vString, x, 1) = "&" Then tString = tString & "&"
            Next
            String_Filter_ForLabel_SpecialCharacters = tString
        Else
            String_Filter_ForLabel_SpecialCharacters = vString
        End If
        Exit Function
    End Function

    Public Function Nothing_toString(ByVal obj As Object) As String
        Nothing_toString = ""
        If Not obj Is Nothing Then
            Nothing_toString = obj.ToString
        End If
        Exit Function
    End Function

    Function String_SubString(ByVal vString As String, ByVal vPositon As String, ByVal length As Integer) As String
        String_SubString = ""
        If length >= Len(vString) Then
            String_SubString = ""
            Exit Function
        End If
        If vPositon.Equals("Front", StringComparison.OrdinalIgnoreCase) Then
            String_SubString = vString.Substring(length)
        ElseIf vPositon.Equals("Back", StringComparison.OrdinalIgnoreCase) Then
            String_SubString = vString.Substring(0, Len(vString) - length)
        End If
    End Function

    Public Function CheckTimeFormat(ByVal vString As String) As Boolean
        CheckTimeFormat = False
        Dim Hour As Decimal = 0, Minute As Decimal = 0, Second As Decimal = 0
        Dim Time() As String = vString.Split(":")
        If Time.Count = 2 Then
            If Not IsNumeric(Time(0)) OrElse Not IsNumeric(Time(1)) OrElse Time(0).Trim.Length <> 2 OrElse Time(1).Trim.Length <> 2 Then
                Exit Function
            End If
            Hour = Val(Time(0))
            Minute = Val(Time(1))
        ElseIf Time.Count = 3 Then
            If Not IsNumeric(Time(0)) OrElse Not IsNumeric(Time(1)) OrElse Not IsNumeric(Time(2)) OrElse Time(0).Trim.Length <> 2 OrElse Time(1).Trim.Length <> 2 OrElse Time(2).Trim.Length <> 2 Then
                Exit Function
            End If
            Hour = Val(Time(0))
            Minute = Val(Time(1))
            Second = Val(Time(2))
        Else
            Exit Function
        End If

        If Hour < 0 OrElse Hour > 23 OrElse Minute < 0 OrElse Minute > 59 OrElse Second < 0 OrElse Second > 59 Then
            Exit Function
        End If

        CheckTimeFormat = True
    End Function

    Public Function KeyReplace_AlphaNumeric(vKey As String) As String
        Dim i As Integer, C As String

        KeyReplace_AlphaNumeric = ""
        For i = 1 To Len(vKey)
            C = Mid(vKey, i, 1)
            If (C >= "0" And C <= "9") Or (C >= "a" And C <= "z") Or (C >= "A" And C <= "Z") Then
            Else
                C = ""
            End If
            KeyReplace_AlphaNumeric = KeyReplace_AlphaNumeric & C
        Next i
    End Function

    Public Sub ClearAllSearchItems()
        vpSearchItem1 = ""
        vpSearchItem2 = ""
        vpSearchItem3 = ""
        vpSearchItem4 = ""
        vpSearchItem5 = ""
        vpSearchItem6 = ""
        vpSearchItem7 = ""
        vpSearchItem8 = ""

        vpSearchItem9 = ""
        vpSearchItem10 = ""
        vpSearchItem11 = ""
        vpSearchItem12 = ""
        vpSearchItem13 = ""
        vpSearchItem14 = ""
    End Sub

    Public Sub ClearAll_IndividualGrpAuth()
        vpSecFieldName = ""
        vpSecFieldNameDefine = ""
        vpSecLock = False
        vpSecVisible = False
    End Sub

    Public Sub String_ReplaceNull(ByVal pTable As String, ByVal pFieldName As String, Optional ByVal pReplaceStr As String = "", _
    Optional ByVal pField1 As String = "", Optional ByVal pFieldName1 As String = "", Optional ByVal pField2 As String = "", Optional ByVal pFieldName2 As String = "", _
    Optional ByVal pField3 As String = "", Optional ByVal pFieldName3 As String = "", Optional ByVal pField4 As String = "", Optional ByVal pFieldName4 As String = "")
        On Error GoTo ErrorHandle
        Dim lSqlStr As String, lCondition As String = ""
        Dim lRs02COAGroup As DataSet

        lSqlStr = "SELECT * FROM " & pTable & " "

        'NOTE: Currently only 4 conditions allow
        'If Condition 1 is empty then will not proceed with other conditions
        'Condition 1 - using pField1 & pFieldName1
        If pField1 <> "" And pFieldName1 <> "" Then
            lCondition = "WHERE " & pField1 & " = '" & pFieldName1 & "' "

            'Condition 2 - using pField2 & pFieldName2
            If pField2 <> "" And pFieldName2 <> "" Then
                lCondition = lCondition & "AND " & pField2 & " = '" & pFieldName2 & "' "

                'Condition 3 - using pField3 & pFieldName3
                If pField3 <> "" And pFieldName3 <> "" Then
                    lCondition = lCondition & "AND " & pField3 & " = '" & pFieldName3 & "' "

                    'Condition 4 - using pField4 & pFieldName4
                    If pField4 <> "" And pFieldName4 <> "" Then
                        lCondition = lCondition & "AND " & pField4 & " = '" & pFieldName4 & "' "
                    End If
                End If
            End If
        End If
        Dim CONN As New SqlClient.SqlConnection(vpConnStr)
        Dim DR As SqlClient.SqlDataReader
        'lRs02COAGroup()
        DR = cls00Connection.getDataReader(lSqlStr & lCondition, CONN)
        If Not DR Is Nothing Then
            'If lRs02COAGroup.Tables(0).Rows.Count > 0 Then
            If IsDBNull(DR.GetValue(DR.GetOrdinal(pFieldName))) Then
                'If IsDBNull(lRs02COAGroup.Tables(0).Rows(0).Field(pFieldName)) Then
                cls00Connection.UpdateData("UPDATE " & pTable & " " & _
                  "SET " & pFieldName & " = '" & pReplaceStr & "' " & lCondition & " ", vpConnStr)
            End If
        End If

        'lRs02COAGroup.Clear()
        'lRs02COAGroup.Dispose()
        'DR.Close()
        DR = Nothing
        CONN.Close()
        CONN.Dispose()
        Exit Sub
ErrorHandle:
        If Err.Number <> 0 Then
            MsgBox("Error occurred in String_CheckNull " & Err.Description)
        End If
    End Sub

    Public Function Num_String(ByVal nNumber As Double, Optional ByVal vTYPE As Integer = 0) As String
        Dim bNegative As Boolean, bHundred As Boolean, bDigits As String = "", vDigits As Decimal

        Num_String = ""

        If nNumber < 0 Then
            nNumber = -nNumber
        End If

        vDigits = Math.Round(Format(nNumber, "0.00") - (Math.Abs(Int(nNumber))), 2)
        If vDigits <> 0 Then
            bDigits = Num_String(vDigits * 100)

            Select Case vTYPE
                'Case 1 '[ANDREW]
                Case 0
                    bDigits = " Cents" & bDigits
            End Select
        End If

        nNumber = Math.Abs(Int(nNumber))

        If nNumber < 1000 Then
            If nNumber \ 100 > 0 Then
                Num_String = Num_String & _
                     Num_String(nNumber \ 100) & " Hundred"
                bHundred = True
            End If
            nNumber = nNumber - ((nNumber \ 100) * 100)
            Dim bNoFirstDigit As Boolean
            bNoFirstDigit = False
            Select Case nNumber \ 10
                Case 0
                    Select Case nNumber Mod 10
                        Case 0
                            If Not bHundred Then
                                Num_String = Num_String & " Zero"
                            End If
                        Case 1 : Num_String = Num_String & " One"
                        Case 2 : Num_String = Num_String & " Two"
                        Case 3 : Num_String = Num_String & " Three"
                        Case 4 : Num_String = Num_String & " Four"
                        Case 5 : Num_String = Num_String & " Five"
                        Case 6 : Num_String = Num_String & " Six"
                        Case 7 : Num_String = Num_String & " Seven"
                        Case 8 : Num_String = Num_String & " Eight"
                        Case 9 : Num_String = Num_String & " Nine"
                    End Select
                    bNoFirstDigit = True
                Case 1
                    Select Case nNumber Mod 10
                        Case 0 : Num_String = Num_String & " Ten"
                        Case 1 : Num_String = Num_String & " Eleven"
                        Case 2 : Num_String = Num_String & " Twelve"
                        Case 3 : Num_String = Num_String & " Thirteen"
                        Case 4 : Num_String = Num_String & " Fourteen"
                        Case 5 : Num_String = Num_String & " Fifteen"
                        Case 6 : Num_String = Num_String & " Sixteen"
                        Case 7 : Num_String = Num_String & " Seventeen"
                        Case 8 : Num_String = Num_String & " Eighteen"
                        Case 9 : Num_String = Num_String & " Nineteen"
                    End Select
                    bNoFirstDigit = True
                Case 2 : Num_String = Num_String & " Twenty"
                Case 3 : Num_String = Num_String & " Thirty"
                Case 4 : Num_String = Num_String & " Forty"
                Case 5 : Num_String = Num_String & " Fifty"
                Case 6 : Num_String = Num_String & " Sixty"
                Case 7 : Num_String = Num_String & " Seventy"
                Case 8 : Num_String = Num_String & " Eighty"
                Case 9 : Num_String = Num_String & " Ninety"
            End Select
            If Not bNoFirstDigit Then
                If nNumber Mod 10 <> 0 Then
                    Num_String = Num_String & "-" & _
                                  Mid(Num_String(nNumber Mod 10), 2)
                End If
            End If
        Else

            Dim nTemp As Double
            nTemp = 10 ^ 12 'trillion
            Do While nTemp >= 1
                If nNumber >= nTemp Then
                    Num_String = Num_String & _
                                  Num_String(Int(nNumber / nTemp))
                    Select Case Int(Math.Log(nTemp) / Math.Log(10) + 0.5)
                        Case 12 : Num_String = Num_String & " Trillion"
                        Case 9 : Num_String = Num_String & " Billion"
                        Case 6 : Num_String = Num_String & " Million"
                        Case 3 : Num_String = Num_String & " Thousand"
                    End Select

                    nNumber = nNumber - (Int(nNumber / nTemp) * nTemp)
                End If
                nTemp = nTemp / 1000
            Loop
        End If

        Select Case vTYPE
            Case 1
                Num_String = Num_String & " Dollars"
        End Select

        If bNegative Then
            Num_String = "Negative" & Num_String
        End If

        If bDigits <> "" Then
            Num_String = Num_String & " and" & bDigits
        End If
    End Function
    'finish
    Public Function m02Setup_GetSingleField(ByVal PSsearchfield As String, ByVal PSsearchValue As String, ByVal PStable As String, _
    ByVal PSreturnField As String) As Object
        '[ANDREW] 290508 2110 ST200805-000090
        '[DESC] This function allow to return single field value from various table as per passed in parameter
        Try
            Dim LSsql As String, LDrSearch As SqlClient.SqlDataReader
            Dim con As New SqlClient.SqlConnection(vpConnStr)
            LSsql = "SELECT * FROM " & PStable & " WHERE " & PSsearchfield & " = '" & PSsearchValue & "' "
            LDrSearch = cls00Connection.getDataReader(LSsql, con)

            If LDrSearch.Read = True Then
                m02Setup_GetSingleField = LDrSearch.GetValue(LDrSearch.GetOrdinal(PSreturnField))
            Else
                m02Setup_GetSingleField = ""
            End If
            LDrSearch.Close()
            con.Close()
        Catch ex As Exception
            MsgBox("<f02Period>.m02Setup_GetSingleField " & ex.Message)
            m02Setup_GetSingleField = ""
        End Try
    End Function

    Function String_Replace(ByVal pString1 As String, _
    ByVal pString2 As String, ByVal pString3 As String) As Boolean

        Dim i As Integer
        Dim lString As String

        String_Replace = False

        lString = pString1
        i = InStr(1, lString, pString2)
        While i <> 0
            String_Replace = True
            If i + Len(pString2) <= Len(lString) Then
                lString = Left(lString, i - 1) + pString3 + _
                Right(lString, Len(lString) - i - Len(pString2) + 1)
            Else
                lString = Left(lString, i - 1) + pString3
            End If

            i = InStr(1, lString, pString2)
        End While

        pString1 = lString
    End Function

    Public Function String_GetNumeric(ByVal pString As String) As String
        Dim tString As String
        Dim x As Integer
        tString = ""
        For x = 1 To Len(pString)
            If IsNumeric(Mid(pString, x, 1)) Then
                tString = tString & Mid(pString, x, 1)
            End If
        Next
        String_GetNumeric = tString
        Exit Function
    End Function

    Function String_SQLDate(ByVal StrDate As String) As String
        String_SQLDate = " NULL "
        If IsDate(StrDate) = False Then Exit Function
        String_SQLDate = " Convert(datetime,'" & CDate(StrDate) & "',103) "
    End Function
#End Region

#Region "CURRENCY"

    Public Sub Currency_ARLedger(ByVal currency As String, ByRef refLedgerCode As String, ByRef refSubLedgerCode As String)
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT ARLedger, ARSubLedger FROM m01Currency WHERE Currency='" & cls00Regional.String_Filter(currency) & "'")
            If RowCount(dsTmp) > 0 Then
                refLedgerCode = GetDsValue(dsTmp, "ARLedger")
                refSubLedgerCode = GetDsValue(dsTmp, "ARSubLedger")
            End If
        End Using
    End Sub

    Public Sub Currency_APLedger(ByVal currency As String, ByRef refLedgerCode As String, ByRef refSubLedgerCode As String)
        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT APLedger, APSubLedger FROM m01Currency WHERE Currency='" & cls00Regional.String_Filter(currency) & "'")
            If RowCount(dsTmp) > 0 Then
                refLedgerCode = GetDsValue(dsTmp, "APLedger")
                refSubLedgerCode = GetDsValue(dsTmp, "APSubLedger")
            End If
        End Using
    End Sub

    Public Function Currency_RateWithNewCurrRateOption(ByVal pCurrency As String, ByVal pYear As Integer, _
                                  ByVal pMonth As Integer, ByVal pDate As String, ByVal pIsAllowAddNewCurrRate As Boolean) As Double
        Currency_RateWithNewCurrRateOption = 1

        Dim dsCurrency As New DataSet

        Try
            If IsDate(pDate) Then
                dsCurrency = cls00Connection.getDataSet("SELECT * FROM m01CurrencyRate " & " WHERE Currency = '" & cls00Regional.String_Filter(pCurrency) & "'" & _
                    " AND Date1 <= CONVERT(DateTime,'" & pDate & "',103) " & _
                    " AND Date2 >= CONVERT(DateTime,'" & pDate & "',103) ", vpConnStr)

                If dsCurrency.Tables(0).Rows.Count > 0 Then
                    If Val(dsCurrency.Tables(0).Rows(0)!ExchangeRate.ToString) <> 0 Then
                        Currency_RateWithNewCurrRateOption = Val(dsCurrency.Tables(0).Rows(0)!ExchangeRate.ToString)
                        Exit Function
                    End If
                End If
            End If

            If pYear = 0 Then
                pYear = Year(Now())
            End If

            If pMonth = 0 Then
                pMonth = Month(Now())
            End If

            Currency_RateWithNewCurrRateOption = Currency_GetCurrencyRate(pCurrency, pYear, pMonth)
            If Currency_RateWithNewCurrRateOption = 0 Then
                Currency_RateWithNewCurrRateOption = 1
                If pIsAllowAddNewCurrRate Then
                    If vppNoticeCurrencyRateNotExists Or vppDefaultPreviouceYearCurrencyRate Then
                        If vppNoticeCurrencyRateNotExists And Not vppDefaultPreviouceYearCurrencyRate Then
                            Call Currency_AddNewCurrency(pCurrency, pYear)
                            Currency_RateWithNewCurrRateOption = Currency_GetCurrencyRate(pCurrency, pYear, pMonth)
                        ElseIf vppNoticeCurrencyRateNotExists And vppDefaultPreviouceYearCurrencyRate Then
                            Dim vPreCurrCode As Decimal = Currency_getLastestRateCode(pCurrency)
                            If vPreCurrCode = 0 Then
                                Call Currency_AddNewCurrency(pCurrency, pYear)
                                Currency_RateWithNewCurrRateOption = Currency_GetCurrencyRate(pCurrency, pYear, pMonth)
                                Currency_RateWithNewCurrRateOption = IIf(Currency_RateWithNewCurrRateOption = 0, 1, Currency_RateWithNewCurrRateOption)
                            Else
                                Call Currency_CopyAddNewCurrency(pCurrency, pYear, vPreCurrCode)
                                Currency_RateWithNewCurrRateOption = Currency_GetCurrencyRate(pCurrency, pYear, pMonth)
                                Currency_RateWithNewCurrRateOption = IIf(Currency_RateWithNewCurrRateOption = 0, 1, Currency_RateWithNewCurrRateOption)
                            End If
                        Else
                            Dim vPreCurrCode As Decimal = Currency_getLastestRateCode(pCurrency)
                            If vPreCurrCode = 0 Then
                                Call Currency_AddNewCurrency(pCurrency, pYear)
                                Currency_RateWithNewCurrRateOption = Currency_GetCurrencyRate(pCurrency, pYear, pMonth)
                                Currency_RateWithNewCurrRateOption = IIf(Currency_RateWithNewCurrRateOption = 0, 1, Currency_RateWithNewCurrRateOption)
                            Else
                                Currency_RateWithNewCurrRateOption = Currency_GetCurrencyRate(pCurrency, cls00Common.pGetFiledValue("m02CurrencyRate", "Year", "Code", vPreCurrCode, vpConnStr), pMonth)
                            End If
                        End If
                    End If
                End If
            End If

            dsCurrency.Clear()
            dsCurrency.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Currency_Rate(ByVal pCurrency As String, Optional ByVal pYear As Integer = 0,
                                  Optional ByVal pMonth As Integer = 0, Optional ByVal pDate As String = "") As Double
        Try
            Return Currency_RateWithNewCurrRateOption(pCurrency, pYear, pMonth, pDate, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Function Currency_GetCurrencyRate(ByVal pCurrency As String, ByVal pYear As Integer, ByVal pMonth As Integer) As Decimal
        Currency_GetCurrencyRate = 0

        If pCurrency = vppCurrBase Then
            Return 1
        End If

        Dim dsCurrency As DataSet = cls00Connection.getDataSet("SELECT * FROM m02CurrencyRate " & " WHERE Currency = '" & cls00Regional.String_Filter(pCurrency) & "'" & " AND Year = " & pYear, vpConnStr)
        With dsCurrency.Tables(0)
            If .Rows.Count > 0 Then
                Select Case pMonth
                    Case 1
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period01.ToString)
                    Case 2
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period02.ToString)
                    Case 3
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period03.ToString)
                    Case 4
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period04.ToString)
                    Case 5
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period05.ToString)
                    Case 6
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period06.ToString)
                    Case 7
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period07.ToString)
                    Case 8
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period08.ToString)
                    Case 9
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period09.ToString)
                    Case 10
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period10.ToString)
                    Case 11
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period11.ToString)
                    Case 12
                        Currency_GetCurrencyRate = CDbl(.Rows(0)!Period12.ToString)
                End Select
            End If
        End With
        dsCurrency.Clear()
        dsCurrency.Dispose()

    End Function

    Private Sub Currency_AddNewCurrency(ByVal pCurrency As String, ByVal pYear As Integer)
        If MsgBox("Currency " & pCurrency & " is not exists in year " & pYear & ", Add new one ?", vbYesNo) = vbYes Then
            Dim intSqlCode As Decimal = cls00Common.InitSqlCode("m02CurrencyRate", "Currency", "STAFFID", vpStaffId, vpConnStr)
            Dim f02CurrencyRateEdit As New z02Setup.f02CurrencyRateEdit
            f02CurrencyRateEdit.setEventAction("ADD")
            f02CurrencyRateEdit.setEventCode(intSqlCode)
            f02CurrencyRateEdit.vInitCurrency = pCurrency
            f02CurrencyRateEdit.vInitYear = pYear
            f02CurrencyRateEdit.ShowDialog()
            f02CurrencyRateEdit.Dispose()
        End If
    End Sub

    Private Sub Currency_CopyAddNewCurrency(ByVal pCurrency As String, ByVal pYear As Integer, ByVal pPreCurrCode As Decimal)
        If MsgBox("Currency " & pCurrency & " is not exists in year " & pYear & ". Get Currency rate for year " & cls00Common.pGetFiledValue("m02CurrencyRate", "Year", "Code", pPreCurrCode, vpConnStr) & " ?", vbYesNo) = vbYes Then
            Dim intSqlCode As Decimal = cls00Common.InitSqlCode("m02CurrencyRate", "Currency", "STAFFID", vpStaffId, vpConnStr)
            Dim f02CurrencyRateEdit As New z02Setup.f02CurrencyRateEdit
            f02CurrencyRateEdit.setEventAction("COPYADD")
            f02CurrencyRateEdit.setEventCode(intSqlCode)
            f02CurrencyRateEdit.vCopyAddDoc = pPreCurrCode
            f02CurrencyRateEdit.vInitCurrency = pCurrency
            f02CurrencyRateEdit.vInitYear = pYear
            f02CurrencyRateEdit.ShowDialog()
            f02CurrencyRateEdit.Dispose()
        End If
    End Sub

    Private Function Currency_getLastestRateCode(ByVal pCurrency As String) As Decimal
        Currency_getLastestRateCode = 0

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT TOP 1 Code FROM m02CurrencyRate WHERE Currency='" & cls00Regional.String_Filter(pCurrency) & "' Order By Year Desc")
        If RowCount(dsTmp) > 0 Then
            Currency_getLastestRateCode = Val(GetDsValue(dsTmp, "Code"))
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Function Currency_Exist(ByVal vCurrency As String) As Boolean
        Dim vdataset As New DataSet

        Currency_Exist = False
        Try
            vdataset = cls00Connection.getDataSet("SELECT Currency FROM m01Currency WHERE Currency = '" & cls00Regional.String_Filter(vCurrency) & "'", vpConnStr)
            If vdataset.Tables(0).Rows.Count <= 0 Then
                Currency_Exist = False
            Else
                Currency_Exist = True
            End If
            vdataset.Clear()
            vdataset.Dispose()
        Catch ex As Exception
            MsgBox("<z00Regional.Currency_Exist> " & ex.Message)
        End Try
    End Function

    Function String_CurrencyFormat(ByVal vNumberWithDecimal As Object) As String
        ' Convert a number into a currency string with 2 decimal place
        ' Attn: Without Currency sign! Rounding to 2 decimal place!
        ' If ERROR: return ""
        If IsNumeric(vNumberWithDecimal) Then
            String_CurrencyFormat = Format$(Math.Round(vNumberWithDecimal, 2), "#,##0.00")
        Else
            String_CurrencyFormat = ""
        End If
    End Function
#End Region

#Region "NUMBER"

    Public Sub Number_KeyPress(ByVal e As System.Windows.Forms.KeyPressEventArgs)
        If Not Asc(e.KeyChar) = 22 Then ' 22 Equal to Crtl + V
            If Not IsNumeric(e.KeyChar) And Not e.KeyChar = vbBack And Not e.KeyChar = "." And Not e.KeyChar = "-" Then
                e.KeyChar = Nothing
            End If
        End If
    End Sub

    Public Function Number_Round(ByVal pNumber As Double, ByVal pDigits As Integer) As Double
        Try
            Dim dblNumber As Double, boolNega As Boolean

            If pNumber >= 0 Then
                boolNega = False
            Else
                boolNega = True
            End If

            dblNumber = Math.Abs(pNumber)
            dblNumber = Math.Round(dblNumber + vpMini, pDigits)

            If boolNega = True Then
                dblNumber = -dblNumber
            End If

            Number_Round = dblNumber
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function Number_Valid(ByVal sNumber As String, ByVal sPrompt As String) As Boolean
        Dim n() As String
        n = Split(sNumber, ".")

        If UBound(n) - LBound(n) > 1 Then
            MsgBox(sPrompt & " has invalid number", vbOKOnly, "Warning")
            Number_Valid = False
        Else
            Number_Valid = True
        End If
    End Function

    Function Number_Width(ByVal vNumber As String, ByVal vIntegar As Integer, ByVal vDecimal As Integer) As Boolean
        Dim intPosition As Integer, intDecimalW As Integer, boolError As Boolean, x As Integer

        boolError = False
        intDecimalW = 0

        For x = 1 To Len(vNumber)
            If Mid(vNumber, x, 1) <> "," Then
                intDecimalW = intDecimalW + 1
            End If
            If Mid(vNumber, x, 1) = "." Then
                intDecimalW = intDecimalW - 1
                Exit For
            End If
        Next

        If intDecimalW > vIntegar Then
            boolError = True
        End If

        If boolError = False Then
            intPosition = InStr(1, vNumber, ".")
            If intPosition <> 0 Then
                intDecimalW = Len(vNumber) - intPosition
                If intDecimalW > vDecimal Then
                    boolError = True
                End If
            End If
        End If

        If boolError = True Then
            MsgBox("Number format is " & vIntegar & "." & vDecimal)
            Number_Width = False
            Exit Function
        End If

        Number_Width = True
    End Function

    Function Number_Dbl(ByVal vNumber As String) As Double
        If IsNumeric(vNumber) Then
            Number_Dbl = CDbl(vNumber)
        Else
            Number_Dbl = 0
        End If
    End Function

    Function Number_AgeExact(ByVal dateBirth As Date, ByVal dateNow As Date) As Integer
        ' Return Age in Integer number (calculate exactly day,month & year)
        ' If ERROR: return -1
        Dim d1 As Integer, m1 As Integer, y1 As Integer
        Dim d2 As Integer, m2 As Integer, y2 As Integer
        Dim a As Integer

        d1 = Int(Day(dateBirth))
        m1 = Int(Month(dateBirth))
        y1 = Int(Year(dateBirth))

        d2 = Int(Day(dateNow))
        m2 = Int(Month(dateNow))
        y2 = Int(Year(dateNow))

        a = y2 - y1
        If a < 0 Then   'RETURN -1 if dateNow < dateBirth
            Number_AgeExact = -1
            Exit Function
        End If
        If a > 0 Then
            If (m2 - m1) < 0 Then 'month of dateNow > month of dateBirth
                a = a - 1
            Else
                If (m2 - m1) = 0 Then
                    If (d2 - d1) < 0 Then a = (a - 1)
                End If
            End If
        End If
        Number_AgeExact = a
    End Function

    'Round to Nearest 0.05 (5 cents)
    Public Function Number_Round_Near_0_05(ByVal vNumber As Double) As Double
        vNumber = Number_Round(vNumber * 20, 0) / 20
        Number_Round_Near_0_05 = vNumber
    End Function

    Public Function GetNumericStr(ByVal pNumber As String) As String
        GetNumericStr = ""
        Dim i As Integer
        For i = 1 To Len(pNumber)
            If IsNumeric(Mid(pNumber, i, 1)) Then
                GetNumericStr = GetNumericStr & Mid(pNumber, i, 1)
            End If
        Next i
    End Function

    Public Function Number_Round_Up(ByVal vNumber As Double, ByVal vDigits As Integer) As Double
        Dim LNnumber As Double, LBnega As Boolean
        vpMini = 0.49 'Round up to nearest Dollar
        If vNumber >= 0 Then
            LBnega = False
        Else
            LBnega = True
        End If

        LNnumber = Math.Abs(vNumber)
        LNnumber = Math.Round(LNnumber + vpMini, vDigits)

        If LBnega = True Then
            LNnumber = -LNnumber
        End If

        Number_Round_Up = LNnumber
    End Function

#End Region

#Region "CHECK"
    'finish
    Function StatusCheck(ByVal pTABLE As String, ByVal pField As String, ByVal pKeyField As String, ByVal pKeyValue As String) As String
        StatusCheck = ""
        Try
            Dim vStr As String = " Select " & String_Filter(pField) & " from " & String_Filter(pTABLE) & " where " & String_Filter(pKeyField) & " = '" & String_Filter(pKeyValue) & "' "
            Dim CONN As New SqlClient.SqlConnection(vpConnStr)
            Dim DR As SqlClient.SqlDataReader = cls00Connection.getDataReader(vStr, CONN)
            If Not DR Is Nothing Then
                StatusCheck = Nothing_toString(DR.GetValue(DR.GetOrdinal(String_Filter(pField))))
                DR.Close()
                DR = Nothing
            Else
                StatusCheck = ""
            End If
            CONN.Close()
            CONN.Dispose()
        Catch ex As Exception
            MsgBox("Error occurred in StatusCheck " & Err.Description)
        End Try
    End Function
    'finish
    Function StatusCheck(ByVal pTABLE As String, ByVal pField As String, ByVal pKeyField As String, ByVal pKeyValue As String, ByVal zConStr As String) As String
        StatusCheck = ""
        If zConStr = "" Then zConStr = vpConnStr
        Try
            Dim vStr As String = " Select " & String_Filter(pField) & " from " & String_Filter(pTABLE) & " where " & String_Filter(pKeyField) & " = '" & String_Filter(pKeyValue) & "' "
            Dim CONN As New SqlClient.SqlConnection(zConStr)
            Dim DR As SqlClient.SqlDataReader = cls00Connection.getDataReader(vStr, CONN)
            If Not DR Is Nothing Then
                StatusCheck = Nothing_toString(DR.GetValue(DR.GetOrdinal(String_Filter(pField))))
                DR.Close()
                DR = Nothing
            Else
                StatusCheck = ""
            End If
            CONN.Close()
            CONN.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    'finish
    Public Function CheckMobileNumber(ByVal MobileNo As String) As Boolean
        CheckMobileNumber = False
        If MobileNo.Length <> 8 Then
            Exit Function
        End If
        If Not (MobileNo.StartsWith("8") Or MobileNo.StartsWith("9")) Then
            Exit Function
        End If
        CheckMobileNumber = True
    End Function

    Public Function CheckSecurityLevel(ByVal LoginName As String, ByVal EntryName As String) As Boolean
        CheckSecurityLevel = False
        Try
            If LoginName = EntryName Then CheckSecurityLevel = True : Exit Function

            Dim ds As New DataSet
            Dim vSecLvlLoginName, vSecLvlEntryName As String
            Dim vSecGroupLogin As String
            ds = cls00Connection.getDataSet("Select SecLevel,SecGroupAuthority from m03Staff where StaffId='" & LoginName & "'")
            vSecLvlLoginName = Val(GetDsValue(ds, "SecLevel"))
            vSecGroupLogin = GetDsValue(ds, "SecGroupAuthority")
            ds.Clear()
            ds = cls00Connection.getDataSet("Select SecLevel from m03Staff where StaffId='" & EntryName & "'")
            vSecLvlEntryName = Val(GetDsValue(ds, "SecLevel"))

            If vSecGroupLogin <> "ADMINISTRATOR" Then
                If vSecLvlLoginName > vSecLvlEntryName Then
                    CheckSecurityLevel = True
                Else
                    MsgBox("Your Security Level is Low. You are not allowed to Edit!", vbCritical)
                End If
            Else
                CheckSecurityLevel = True
            End If

        Catch ex As Exception
            MsgBox("<Z00Regional.CheckSecurityLevel> " & ex.Message)
        End Try
    End Function
#End Region

#Region "NRIC"
    ' ************************ Validate IC No.
    Public Function P0ValIc(ByVal LSicno As String) As String
        On Error GoTo errHandler
        ' lsicno - checked ic number
        ' return back the reference letter
        Dim X, xx As Integer
        Dim blnNewCheckSum As Boolean, strICPrefix As String
        '[/ANDREW] 20110527 1237 ST1105-119 Declare blnNewCheckSum variable to indicate whether its new calc _
        'for the CheckSum means for ICNo starts with "T" or "G". The calc remain as original
        blnNewCheckSum = False
        strICPrefix = ""
        strICPrefix = Left(LSicno, 1)
        If IsNumeric(strICPrefix) = True Then
            strICPrefix = "S"
        Else
            LSicno = Mid(LSicno, 2, Len(LSicno) - 1)
        End If

        If strICPrefix = "T" Or strICPrefix = "G" Or strICPrefix = "S" Or strICPrefix = "F" Then
            If strICPrefix = "T" Or strICPrefix = "G" Then blnNewCheckSum = True

        Else
            strICPrefix = "@"
        End If

        If Len(LSicno) > 9 Then
            P0ValIc = ""
        ElseIf strICPrefix = "@" Then
            P0ValIc = "@"
        Else
            X = 1
            xx = 0
            Do While X <= 7
                xx = Val(Mid(LSicno, X, 1)) * Val(Mid("2765432", X, 1)) + xx
                X = X + 1
            Loop
            If blnNewCheckSum = True Then xx = xx + 4 '[ANDREW] 20110527 1237 ST1105-119
            xx = 11 - (xx Mod 11)

            If strICPrefix = "T" Or strICPrefix = "S" Then
                P0ValIc = Mid("ABCDEFGHIZJ", xx, 1)
            ElseIf strICPrefix = "F" Or strICPrefix = "G" Then
                P0ValIc = Mid("KLMNPQRTUW", xx, 1)
            Else
                P0ValIc = ""
            End If
        End If
        '[ANDREW/] ST1105-119
        Exit Function
errHandler:
        MsgBox(Err.Number & "  " & Err.Description, , "Function-P0ValIc")
        P0ValIc = " "
    End Function
#End Region
    Public Function CheckFileNameRestriction(ByVal fileName As String) As Boolean
        '[jiancheng] 20130724 ST201307-134
        CheckFileNameRestriction = False
        If fileName.Contains("\") Or fileName.Contains("/") Or fileName.Contains(":") Or fileName.Contains("*") Or fileName.Contains("?") Or fileName.Contains("""") Or fileName.Contains("<") Or fileName.Contains(">") Or fileName.Contains("|") Then
            CheckFileNameRestriction = True
        End If
    End Function

    Public Function ReplaceFileNameRestriction(ByVal fileName As String) As String
        '[jiancheng] 20130724 ST201307-134
        fileName = fileName.Replace("\", "")
        fileName = fileName.Replace("/", "")
        fileName = fileName.Replace(":", "")
        fileName = fileName.Replace("?", "")
        fileName = fileName.Replace("""", "")
        fileName = fileName.Replace("<", "")
        fileName = fileName.Replace(">", "")
        fileName = fileName.Replace("|", "")
        ReplaceFileNameRestriction = fileName
    End Function


    Public Function GetLastNMonthDate(ByVal dateNow As Date, ByVal count As Integer) As String
        '[jiancheng] 20130916 ST201309-113
        GetLastNMonthDate = ""
        Dim sourceDate As Date
        Dim day As Integer = CInt(dateNow.ToString("dd"))
        Dim daysInThisMonth As Integer = DateTime.DaysInMonth(Year(dateNow), Month(dateNow))
        Dim daysInLastNMonth As Integer = DateTime.DaysInMonth(Year(dateNow.AddMonths(-count)), Month(dateNow.AddMonths(-count)))

        If daysInThisMonth >= daysInLastNMonth Then
            sourceDate = dateNow.AddMonths(-count)
        Else
            If day = daysInThisMonth Then
                sourceDate = dateNow.AddMonths(-count).AddDays(daysInLastNMonth - daysInThisMonth)
            Else
                sourceDate = dateNow.AddMonths(-count)
            End If
        End If
        GetLastNMonthDate = sourceDate.ToString("dd/MM/yyyy")
    End Function

    Public Function UrlEncode(ByVal str As String) As String
        UrlEncode = ""
        Try
            Dim sb As System.Text.StringBuilder = New System.Text.StringBuilder()
            Dim byStr() As Byte = System.Text.Encoding.UTF8.GetBytes(str)
            For i = 0 To byStr.Length - 1
                sb.Append("%" & Convert.ToString(byStr(i), 16))
            Next
            Return (sb.ToString())
        Catch ex As Exception
            MsgBox("<z00Regional.UrlEncode> " & ex.Message)
        End Try
    End Function

    Public Sub GPSTrace(ByVal pTraceID As String, Optional ByVal pTraceID2 As String = "")
        Try
            If pTraceID = "" Then Exit Sub
            Dim vVehicleNo As String = ""

            If Trim(pTraceID) <> "" Then
                vVehicleNo = pTraceID
            End If
            If Trim(pTraceID2) <> "" Then
                vVehicleNo = vVehicleNo & "|" & pTraceID2
            End If

            Dim vGPSTYPE As String = cls07Parameter.Parameter_Retrieve("GPS-type")
            Dim vGPSUsername As String = cls07Parameter.Parameter_Retrieve("GPS-Login-Username")
            Dim vGPSPassword As String = cls07Parameter.Parameter_Retrieve("GPS-Login-Password")

            If vGPSTYPE = "V3Teletech" Then
                Dim labelValue As String = UrlEncode(vVehicleNo)
                Dim uidValue As String = UrlEncode(vGPSUsername)
                Dim pwdValue As String = UrlEncode(vGPSPassword)


                Dim urlLabel As String = UrlEncode("LABEL")
                Dim urlUid As String = UrlEncode("UID")
                Dim urlPwd As String = UrlEncode("PWD")
                Dim urlStr As String = "http://app.v3teletech.com/V3Nity/Track/v3_map.jsp?" & urlLabel & "=" & labelValue & "&" & urlUid & "=" & uidValue & "&" & urlPwd & "=" & pwdValue
                Process.Start(urlStr)
            End If
        Catch ex As Exception
            MsgBox("<f33VehicleScheduling.pGPSTrace> " & ex.Message)
        End Try
    End Sub

End Class
