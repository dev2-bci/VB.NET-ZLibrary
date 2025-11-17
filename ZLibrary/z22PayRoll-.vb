Public Class z22PayRoll
    'finish
    Function m22PayrollCycleDet_CPFbase(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Ds22PayRevision As DataSet, Optional ByVal CpfLimitYN As String = "") As Double
        m22PayrollCycleDet_CPFbase = 0
        Try
            Dim vRsTemp As New DataSet, vSql As String, vRsCPFupperLimit As New DataSet

            '[ANDREW] 310709 1121 ST0907-96 Amend vSql: Add check "CPFBase <> 0"
            vSql = "SELECT Sum(CPFbase) as sCPFbase, SUM(Amount) AS TtlAmt FROM m22PayrollCycleDet WHERE " & _
                    "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
                    "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " & _
                    "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' AND " & _
                    "CPFBase <> 0 "
            If CpfLimitYN = "N" Then
                vSql = vSql & " AND Type IN (SELECT Type FROM m22PayrollType WHERE CpfLimitYN = 'N') "
            ElseIf CpfLimitYN = "Y" Then
                vSql = vSql & " AND Type NOT IN (SELECT Type FROM m22PayrollType WHERE CpfLimitYN = 'N') "
            End If
            vRsTemp = cls00Connection.getDataSet(vSql, vpConnStr)
            With vRsTemp
                If .Tables(0).Rows.Count <= 0 Then
                    m22PayrollCycleDet_CPFbase = 0
                Else
                    'vSql = "SELECT CPFsub FROM m03Staff WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' "
                    'vRsCPFupperLimit = cls00Connection.getDataSet(vSql, vpConnStr)
                    If Ds22PayRevision.Tables(0).Rows.Count <= 0 Then Exit Function

                    Dim LScpfSub As String
                    LScpfSub = cls00Regional.Nothing_toString(Ds22PayRevision.Tables(0).Rows(0)!CPFsub)
                    If LScpfSub = "" Then Exit Function

                    vSql = "SELECT * FROM m22CPF A,M22CPFHEADER B WHERE A.REFSQLCODE=B.CODE and A.CPFsub = '" & _
            cls00Regional.String_Filter(LScpfSub) & "' AND B.CalPeriodFrom<='" & vPeriod & "' and B.CalPeriodTo>='" & vPeriod & "' "

                    vRsCPFupperLimit = cls00Connection.getDataSet(vSql, vpConnStr)
                    If vRsCPFupperLimit.Tables(0).Rows.Count <= 0 Then Exit Function

                    If Val(cls00Regional.Nothing_toString(vRsTemp.Tables(0).Rows(0)!TtlAmt)) < Val(cls00Regional.Nothing_toString(vRsCPFupperLimit.Tables(0).Rows(0)!UpperLimit)) Or CpfLimitYN = "N" Then
                        m22PayrollCycleDet_CPFbase = Val(cls00Regional.Nothing_toString(vRsTemp.Tables(0).Rows(0)!TtlAmt))
                    Else
                        m22PayrollCycleDet_CPFbase = Val(cls00Regional.Nothing_toString(vRsCPFupperLimit.Tables(0).Rows(0)!UpperLimit))
                    End If
                End If
            End With
            vRsTemp.Clear()
            vRsTemp.Dispose()
            vRsCPFupperLimit.Clear()
            vRsCPFupperLimit.Dispose()
        Catch ex As Exception
            MsgBox("<z22PayRoll.m22PayrollCycleDet_CPFbase> " & ex.Message)
        End Try
    End Function
    'finish
    Function m22PayrollCycle_PeriodLockYN(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As String
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("SELECT PeriodLockYN FROM m22PayrollCycle WHERE StaffID LIKE '" & cls00Regional.String_Filter(vStaffID) & "' AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")
        If RowCount(ds) <= 0 Then
            m22PayrollCycle_PeriodLockYN = ""
        Else
            m22PayrollCycle_PeriodLockYN = GetDsValue(ds, "PeriodLockYN")
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    'finish
    Function m22PayrollCycle_GenerateMethod(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As String
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT GenerateMethod FROM m22PayrollCycle WHERE " & _
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " & _
                "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")

        If RowCount(vRsTemp) <= 0 Then
            m22PayrollCycle_GenerateMethod = ""
        Else
            m22PayrollCycle_GenerateMethod = GetDsValue(vRsTemp, "GenerateMethod")
        End If

        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m22PayrollCycle_AdvancePayYN(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As String
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT AdvancePayYN FROM m22PayrollCycle WHERE " & _
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " & _
                "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")

        If RowCount(vRsTemp) <= 0 Then
            m22PayrollCycle_AdvancePayYN = ""
        Else
            m22PayrollCycle_AdvancePayYN = GetDsValue(vRsTemp, "AdvancePayYN")
        End If
     
        vRsTemp.Clear() : vRsTemp.Dispose()
        Exit Function
    End Function
    'finish
    Function m22Computation_Period(ByVal pDate As String) As String
        m22Computation_Period = ""
        If Not IsDate(pDate) Then Exit Function
        Dim ds As New DataSet, vSql As String
        vSql = "SELECT Period FROM m22Computation WHERE DateFrom <= CONVERT(DateTime,'" & pDate & "',103) " & _
            "AND DateTo >= CONVERT(DateTime,'" & pDate & "',103) "
        ds = cls00Connection.getDataSet(vSql)

        If RowCount(ds) > 0 Then
            m22Computation_Period = GetDsValue(ds, "Period")
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    'finish
    Function m22PayrollCycle_Exist(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Boolean
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT StaffID FROM m22PayrollCycle WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")
        If RowCount(vRsTemp) <= 0 Then
            m22PayrollCycle_Exist = False
        Else
            m22PayrollCycle_Exist = True
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m03Staff_FundByEmployer(ByVal vStaffID As String) As Boolean
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT FundByEmployer FROM m03Staff WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' ")

        If RowCount(vRsTemp) <= 0 Then
            m03Staff_FundByEmployer = False
        Else
            If DBNull2False(vRsTemp.Tables(0).Rows(0)!Fundbyemployer) = False Then
                m03Staff_FundByEmployer = False
            Else
                m03Staff_FundByEmployer = True
            End If
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function

#Region "Compute Process Function"
    'finish 'already get new function 
    Function ProcessStaffPay(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Boolean
        ProcessStaffPay = False
        If vStaffID = "" Or vPeriod = "" Or vCycle = "" Then Exit Function
        Try
            Dim SqlStr As String = ""
            If m22PayrollCycle_Exist(vStaffID, vPeriod, vCycle) = False Then
                SqlStr = "INSERT INTO m22PayrollCycle (STAFFID,PERIOD,CYCLE)VALUES('" & cls00Regional.String_Filter(vStaffID) & "','" & cls00Regional.String_Filter(vPeriod) & "','" & cls00Regional.String_Filter(vCycle) & "')"
                cls00Connection.UpdateData(SqlStr)
                ProcessClearPay(vStaffID, vPeriod, vCycle) 'off set zero 
            Else
                ProcessClearPay(vStaffID, vPeriod, vCycle) 'off set zero 
                SqlStr = "DELETE FROM m22PayrollCycleDet WHERE STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'"
                cls00Connection.UpdateData(SqlStr)
            End If

            Dim DS As New DataSet
            'CHECK PERIOD
            Dim DateFrom As Date = Now, DateTo As Date = Now
            DS = cls00Connection.getDataSet("SELECT  * FROM m22Computation WHERE PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'")
            If RowCount(DS) > 0 Then
                DateFrom = CDate(DS.Tables(0).Rows(0)!DateFrom)
                DateTo = CDate(DS.Tables(0).Rows(0)!DateTo)
            Else
                'SAVE EC= CAN NOT FIND COMPUTATION PERIOD AND CYCLE 
                MsgBox("Cannot Find computation period and cycle")
                Exit Function
            End If
            DS.Clear()
            'CHECK STAFF
            DS = cls00Connection.getDataSet("select * from m03staff  where (Dateleft is null  or Dateleft >= convert(datetime,'" & "01/" & Strings.Right(vPeriod, 2) & "/" & Strings.Left(vPeriod, 4) & "',103)) and DateJoin <=convert(datetime,'" & DateTo & "',103) and type<>'' and type<>'NOT APPLICABLE' AND PAYBASIS LIKE '%" & vCycle & "%' AND STAFFID='" & cls00Regional.String_Filter(vStaffID) & "'")
            If RowCount(DS) <= 0 Then
                'SAVE EC= NOT DATEJOIN  CAN NOT FIND STAFF 
                MsgBox("Date Join, Date Left, Type, Pay Basis is not set correctly")
                Exit Function
            End If
            DS.Clear()

            If m22PayrollCycle_PeriodLockYN(vStaffID, vPeriod, vCycle) = "Y" Then
                'SAVE EC= PERIOD LOCK
                MsgBox("Period Lock")
                Exit Function
            End If

            'If m22PayrollCycle_GenerateMethod(vStaffID, vPeriod, vCycle) <> "MAN" And m22PayrollCycle_PeriodLockYN(vStaffID, vPeriod, vCycle) <> "Y" And _
            '           m22PayrollCycle_AdvancePayYN(vStaffID, vPeriod, vCycle) <> "Y" Then

            Dim Ds22PayRevision As New DataSet
            Ds22PayRevision = cls00Connection.getDataSet("select top 1 * from m22PayRevision where EffectPeriod<='" & cls00Regional.String_Filter(vPeriod) & "' and staffid='" & cls00Regional.String_Filter(vStaffID) & "' order by EffectPeriod desc, EffectDate DESC, EntryDate DESC")
            If RowCount(Ds22PayRevision) <= 0 Then
                'SAVE EC= NO PAY REVISION
                MsgBox("No Pay Revision")
                Exit Function
            End If

            Call Compute_BasicPay(vStaffID, vPeriod, vCycle, DateFrom, DateTo, Ds22PayRevision)

            Call Compute_Allowance(vStaffID, vPeriod, vCycle, DateFrom, DateTo, Ds22PayRevision, 0)

            'Compute_FWL(vStaffID, vPeriod, vCycle, 0)

            If GetDsValue(Ds22PayRevision, "SDLYN") = "Y" And vCycle = "PAY" Then Call Compute_SDL(vStaffID, vPeriod, vCycle, Ds22PayRevision)

            If vCycle = "PAY" Then Call Compute_Fund(vStaffID, vPeriod, vCycle, Ds22PayRevision)

            Call m22PayrollCycle_Update(vStaffID, vPeriod, vCycle, Ds22PayRevision, DateFrom, DateTo)

            Call m22PayrollCycle_AnnualLimit(vStaffID, vPeriod, vCycle, Ds22PayRevision, DateFrom, DateTo)

            'End If
            DS.Clear()
            DS.Dispose()
            Ds22PayRevision.Clear()
            Ds22PayRevision.Dispose()
        Catch ex As Exception
            MsgBox("<z22Payroll.ProcessStaffPay> " & ex.Message)
        End Try

        ProcessStaffPay = True
    End Function
    'finish
    Sub ProcessClearPay(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) 'off set zero 
        Dim SqlStr As String = ""
        SqlStr = "update m22PayrollCycle set BasicPay=0,SDL=0,FWL=0,FUND=0,ALLOWANCE=0,DEDUCTION=0,NS=0,ADHOC=0,CPFEMPLOYEE=0,CPFEMPLOYER=0,CPFBASE=0,NETTPAY=0,NORMALHOURS=0,OT1_5HOURS=0,OT2HOURS=0,OTREF=0,BONUSREF=0,DIRECTORREF=0,ORICPFBASE=0,CPFLIMIT=0,MEAL=0,TRANSPORT=0,SHIFT=0,SDLBASE=0,REIMBURSEMENTREF=0,TRANSPORTREF=0,ENTERTAINMENTREF=0,OTHERSREF=0,NSREF=0,ADDITIONREF=0,COMMISSIONREF=0,NORMALAMT=0,OT1_5AMT=0,OT2AMT=0,BONUS=0,ALLOWANCE_CPF=0,NOTIR8AREF=0,CHEQUE='',LATEDEDUCT=0,PAYVNO='',PAYVAMT=0,ADDWAGE=0 WHERE STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'"
        cls00Connection.UpdateData(SqlStr)
    End Sub
    'finish
    Sub ProcessErrorCode(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Errorcode As String) 'off set zero 
        Dim SqlStr As String = ""
        SqlStr = "update m22PayrollCycle set errorcode='" & Strings.Left(Errorcode, 4) & "' WHERE STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'"
        cls00Connection.UpdateData(SqlStr)
    End Sub
    'finish half 'already get new function
    Function Compute_BasicPay(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal vDateFrom As Date, ByVal vDateTo As Date, ByVal Ds22PayRevision As DataSet) As Boolean
        Compute_BasicPay = False
        'Prepare the dates for Calculation of the Partial Payment & Partial FWL
        Dim LDstartDate As Date, LDendDate As Date
        Dim LDdatefrom As Date, LDdateto As Date
        Dim DsStaff As New DataSet
        DsStaff = cls00Connection.getDataSet("select * from m03staff where staffid='" & cls00Regional.String_Filter(vStaffID) & "'")
        LDdatefrom = CDate(vDateFrom)
        LDdateto = CDate(vDateTo)
        LDstartDate = CDate("31/12/2099")
        LDendDate = CDate("01/01/1900")
        If Not DsStaff.Tables(0).Rows(0)!DateJoin Is Nothing Or Not DsStaff.Tables(0).Rows(0)!DateLeft Is Nothing Then
            If IsDate(GetDsValue(DsStaff, "DateJoin")) Then
                'If CDate(GetDsValue(DsStaff, "DateJoin")) >= LDstartDate And CDate(GetDsValue(DsStaff, "DateJoin")) <= LDendDate Then
                LDstartDate = CDate(GetDsValue(DsStaff, "DateJoin"))
                'End If
            End If
            If IsDate(GetDsValue(DsStaff, "DateLeft")) Then
                'If CDate(GetDsValue(DsStaff, "DateLeft")) >= LDstartDate And CDate(GetDsValue(DsStaff, "DateLeft")) <= LDendDate Then
                LDendDate = CDate(GetDsValue(DsStaff, "DateLeft"))
                'End If
            End If
        End If

        If UCase(GetDsValue(DsStaff, "PayBasis")) Like "*" & UCase(vCycle) & "*" Then
            Dim LNbasic As Double = 0, LNtrueCPFbase As Double = 0, LNcpfEmployee As Double = 0, LNcpfEmployer As Double = 0, LNcpfLimit As Double = 0
            Dim LNcpfSub As String = GetDsValue(Ds22PayRevision, "CPFsub")
            Dim LNcpfNo As String = GetDsValue(Ds22PayRevision, "CPFNo")

            If UCase(GetDsValue(Ds22PayRevision, "paycompute")) = "MOM-SING" Then
                LNbasic = Val(GetDsValue(Ds22PayRevision, "BasicPay")) / (Val(GetDsValue(DsStaff, "PayBasis")) + 1)
                'If vppZpayrollPartialCal <> "N" And (Not DsStaff.Tables(0).Rows(0)!DateJoin Is Nothing Or Not DsStaff.Tables(0).Rows(0)!DateLeft Is Nothing) Then
                If (LDstartDate > LDdatefrom And LDstartDate <= LDdateto) Or (LDendDate < LDdateto And LDendDate >= LDdatefrom) Then
                    Dim Ds22PayrollSumm As New DataSet
                    Ds22PayrollSumm = cls00Connection.getDataSet("select * from m22PayrollCycle where staffid='" & cls00Regional.String_Filter(vStaffID) & "' and period='" & cls00Regional.String_Filter(vPeriod) & "' and cycle='" & cls00Regional.String_Filter(vCycle) & "' ")
                    Dim WorkDaysActual As Double = Val(GetDsValue(Ds22PayrollSumm, "WorkDays"))
                    Ds22PayrollSumm.Clear()
                    Ds22PayrollSumm.Dispose()

                    Dim Ds22PayrollPeriod As New DataSet
                    Ds22PayrollPeriod = cls00Connection.getDataSet("select * from m22Computation where period='" & cls00Regional.String_Filter(vPeriod) & "' and cycle='" & cls00Regional.String_Filter(vCycle) & "'")
                    Dim WorkDays As Double = Val(GetDsValue(Ds22PayrollPeriod, "WorkDays"))
                    Ds22PayrollPeriod.Clear()
                    Ds22PayrollPeriod.Dispose()
                    LNbasic = cls00Regional.Number_Round(LNbasic * WorkDaysActual / WorkDays, 2)
                End If
            Else
                LNbasic = Val(GetDsValue(Ds22PayRevision, "BasicPay")) / (Val(GetDsValue(DsStaff, "PayBasis")) + 1)
                'If vppZpayrollPartialCal <> "N" And (Not DsStaff.Tables(0).Rows(0)!DateJoin Is Nothing Or Not DsStaff.Tables(0).Rows(0)!DateLeft Is Nothing) Then
                If (LDstartDate > LDdatefrom And LDstartDate <= LDdateto) Or (LDendDate < LDdateto And LDendDate >= LDdatefrom) Then
                    LNbasic = cls00Regional.Number_Round(LNbasic * (DateDiff(DateInterval.Day, LDstartDate, LDendDate) + 1) / (DateDiff(DateInterval.Day, LDdatefrom, LDdateto) + 1), 2)
                End If
            End If

            If LNcpfNo = "" Or LNcpfNo = "NIL" Then
                LNtrueCPFbase = 0
            Else
                LNtrueCPFbase = LNbasic
            End If
            'use or not ? 'If GetDsValue(Ds22PayRevision, "cpfgroup") <> "" And GetDsValue(Ds22PayRevision, "cpfsub") <> "" Then LNtrueCPFbase = LNbasic 
            Call m22Payroll_CPF(vStaffID, LNtrueCPFbase, 0, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, LNcpfSub, vPeriod, vDateFrom, vDateTo, LNbasic, "OW")
            Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, _
                            Now, "BASIC", "BASIC", "BASIC SALARY", 1, LNbasic, LNbasic, _
                            LNtrueCPFbase, "", "", "", LNcpfEmployee, LNcpfEmployer)
            Call m22PayrollCycleDet_InsertBasic(vStaffID, vPeriod, vCycle, vDateFrom, vDateTo, LNcpfSub, LNbasic)
        End If
        Compute_BasicPay = True
    End Function
    'finish  'already get new function
    Function Compute_Allowance(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal vDateFrom As Date, ByVal vDateTo As Date, ByVal Ds22PayRevision As DataSet, ByVal vBasic As Double) As Boolean
        Compute_Allowance = False
        Dim LNcpfSub As String = GetDsValue(Ds22PayRevision, "CPFsub")
        Dim LNcpfNo As String = GetDsValue(Ds22PayRevision, "CPFNo")

        Dim DS22EmpAllowance As New DataSet
        DS22EmpAllowance = cls00Connection.getDataSet("select * from m22EmpAllowance where staffid='" & cls00Regional.String_Filter(vStaffID) & "' and (period='" & cls00Regional.String_Filter(vPeriod) & "' or period ='' or period is null) and cycle='" & cls00Regional.String_Filter(vCycle) & "'")
        If RowCount(DS22EmpAllowance) > 0 Then
            For i = 0 To RowCount(DS22EmpAllowance) - 1
                Dim LNcpfBase As Double = 0, LNcpfEmployee As Double = 0, LNcpfEmployer As Double = 0, _
                            LNtrueCPFbase As Double = 0, LNcpfLimit As Double = 0
                'LNcpfBase = IIf(m22Allowance_CPF(Val(GetDsValue(DS22EmpAllowance, "AllowanceCode", i))), Val(GetDsValue(DS22EmpAllowance, "Amount", i)), 0)
                LNcpfBase = IIf(DBNull2False(DS22EmpAllowance.Tables(0).Rows(i)!CPF), Val(GetDsValue(DS22EmpAllowance, "Amount", i)), 0)
                If LNcpfNo = "" Or LNcpfNo = "NIL" Then
                    LNtrueCPFbase = 0
                Else
                    LNtrueCPFbase = LNcpfBase
                End If

                If m22PayrollType_CpfLimitYN("ALLOWANCE") = "N" Then
                    Call m22Payroll_CPF(vStaffID, 0, LNtrueCPFbase, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, LNcpfSub, vPeriod, vDateFrom, vDateTo, vBasic)
                Else
                    Call m22Payroll_CPF(vStaffID, LNtrueCPFbase, 0, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, LNcpfSub, vPeriod, vDateFrom, vDateTo, vBasic)
                End If

                Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, _
                       Now, "ALLOWANCE", GetDsValue(DS22EmpAllowance, "AllowanceCode", i), GetDsValue(DS22EmpAllowance, "Description", i), 1, _
                       Val(GetDsValue(DS22EmpAllowance, "Amount", i)), Val(GetDsValue(DS22EmpAllowance, "Amount", i)), _
                       LNtrueCPFbase, GetDsValue(DS22EmpAllowance, "reftype", i), GetDsValue(DS22EmpAllowance, "ledgercode", i), GetDsValue(DS22EmpAllowance, "subledgercode", i), GetDsValue(DS22EmpAllowance, "note", i), LNcpfEmployee, LNcpfEmployer)
            Next i
            DS22EmpAllowance.Clear()
            DS22EmpAllowance.Dispose()
        End If
        Compute_Allowance = True
    End Function
    'finish
    Function Compute_FWL(ByVal vCompute() As String, ByVal Ds22PayRevision As DataSet, ByVal vNeedInsert As Boolean) As Double
        Compute_FWL = 0
        If RowCount(Ds22PayRevision) <= 0 Then Exit Function
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        Dim LSfwlcode As String = Trim$(GetDsValue(Ds22PayRevision, "FWLCode"))
        Dim LNfwlAmount As Double = 0
        If LSfwlcode <> "" Then
            Dim LNrate As Double, LNqty As Double
            LNqty = (DateDiff(DateInterval.Day, vDateFrom, vDateTo) + 1)
            LNrate = m22FWL_DailyLevy(LSfwlcode)
            LNfwlAmount = LNqty * LNrate

            If LNfwlAmount < m22FWL_MonthlyLevy(LSfwlcode) And LNqty <> Day(DateAdd(DateInterval.Day, -1, DateSerial(Year(vDateFrom), Month(vDateFrom) + 1, 1))) Then
                'Use Daily Levy when daily rate is lower and worker not working whole month
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "FWL", LSfwlcode, m22FWL_Description(LSfwlcode), LNqty, LNrate, LNfwlAmount, 0, "", "", "")
            Else                                                    'Use Monthly Levy
                LNfwlAmount = m22FWL_MonthlyLevy(LSfwlcode)
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "FWL", LSfwlcode, m22FWL_Description(LSfwlcode), 1, LNfwlAmount, LNfwlAmount, 0, "", "", "")
            End If
            Compute_FWL = LNfwlAmount
        End If
    End Function
    'finish 'already get new function
    Function Compute_SDL(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Ds22PayRevision As DataSet) As Boolean
        Compute_SDL = False
        Call m22PayrollCycleDet_InsertSDL(vStaffID, vPeriod, vCycle, IIf(vppZpayrollSdlCpf = "Y", m22PayrollCycleDet_CPFbase(vStaffID, vPeriod, vCycle, Ds22PayRevision), 0))
        Compute_SDL = True
    End Function
    'finish
    Private Sub m22PayrollCycleDet_InsertSDL(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, Optional ByVal LNtotal As Double = 0)
        Dim vRsTemp As New DataSet
        'Recalculate SDL base if Value Pass in is ZERO and Parameter shows to recalculate
        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22SDL where CalPeriodFrom<='" & vPeriod & "' and CalPeriodTo>='" & vPeriod & "'")
        If RowCount(vRsTemp) > 0 Then
            Dim LNrenumeration As Double, LNpct As Double, LNminAmount As Double, LNsalaryCeiling As Double, LNsdl As Double
            LNrenumeration = Val(GetDsValue(vRsTemp, "Renumeration"))
            LNpct = Val(GetDsValue(vRsTemp, "PCT"))
            LNminAmount = Val(GetDsValue(vRsTemp, "MinAmount"))
            LNsalaryCeiling = Val(GetDsValue(vRsTemp, "SalaryCeiling"))

            LNsdl = 0
            If LNtotal > LNsalaryCeiling Then
                LNtotal = LNsalaryCeiling
            End If
            LNsdl = Math.Round(LNtotal * LNpct / 100 + vpMini, 2)
            If LNsdl < LNminAmount Then LNsdl = LNminAmount

            If LNsdl > 0 Then
                Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, "SDL", "SDL", "Skill Development Levy", 1, LNsdl, LNsdl, 0, "", "", "", , , , LNtotal)
            End If
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Sub
    'finish
    Function Compute_Fund(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Ds22PayRevision As DataSet) As Boolean
        Compute_Fund = False
        Dim LSfundcode As String = Trim$(GetDsValue(Ds22PayRevision, "FundCode"))
        Dim LNfundAmount As Double = 0
        If LSfundcode <> "" Then
            Dim LNbase As Double
            If vppZpayrollFundCpf = "Y" Then    ' Use CPF Base
                LNbase = m22PayrollCycleDet_CPFbase(vStaffID, vPeriod, vCycle, Ds22PayRevision)
            Else                                ' Use Gross Salary
                LNbase = m22PayrollCycleDet_Gross(vStaffID, vPeriod)
            End If
            LNfundAmount = m22Fund_Amount(LSfundcode, LNbase)

            Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, _
            Now, "FUND", LSfundcode, m22Fund_Description(LSfundcode, LNbase), 1, _
            -LNfundAmount, -LNfundAmount, 0, "", "", "")
        End If

        Compute_Fund = True
    End Function
    'finish
    Function m22PayrollCycleDet_Gross(ByVal vStaffID As String, ByVal vPeriod As String) As Double
        Dim vRsTemp As New DataSet

        Dim LNtotal As Double
        LNtotal = 0

        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22PayrollCycleDet WHERE " & _
            "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
            "Period = '" & cls00Regional.String_Filter(vPeriod) & "' ")

        For i = 0 To RowCount(vRsTemp) - 1
            Select Case UCase(GetDsValue(vRsTemp, "Type", i))
                Case "BASIC"
                    LNtotal = LNtotal + Val(GetDsValue(vRsTemp, "Amount", i))
                Case "FWL"
                Case "FUND"
                    LNtotal = LNtotal + Val(GetDsValue(vRsTemp, "Amount", i))
                Case "ALLOWANCE"
                    LNtotal = LNtotal + Val(GetDsValue(vRsTemp, "Amount", i))
                Case "DEDUCTION"
                    LNtotal = LNtotal + Val(GetDsValue(vRsTemp, "Amount", i))
                Case "NS"
                    LNtotal = LNtotal + Val(GetDsValue(vRsTemp, "Amount", i))
                Case "ADHOC"
                    LNtotal = LNtotal + Val(GetDsValue(vRsTemp, "Amount", i))
                Case Else
                    LNtotal = LNtotal + Val(GetDsValue(vRsTemp, "Amount", i))
            End Select
        Next i
        m22PayrollCycleDet_Gross = LNtotal
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m22Fund_Amount(ByVal vFundcode As String, Optional ByVal pWage As Double = 0) As Double
        Dim vRsTemp As New DataSet
        If pWage = 0 Then
            vRsTemp = cls00Connection.getDataSet("SELECT Amount FROM m22Fund WHERE Fundcode = '" & cls00Regional.String_Filter(vFundcode) & "' ")
        Else
            vRsTemp = cls00Connection.getDataSet("SELECT Amount FROM m22Fund WHERE Fundcode = '" & cls00Regional.String_Filter(vFundcode) & "'  AND StartWage <= " & pWage & " AND EndWage >= " & pWage)
        End If
        If RowCount(vRsTemp) <= 0 Then
            m22Fund_Amount = 0
        Else
            m22Fund_Amount = Val(GetDsValue(vRsTemp, "Amount"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m22Fund_Description(ByVal vFundcode As String, Optional ByVal vAmount As Double = 0) As String
        Dim vRsTemp As New DataSet
            If vAmount <> 0 Then
                vRsTemp = cls00Connection.getDataSet("SELECT Description FROM m22Fund WHERE Fundcode = '" & cls00Regional.String_Filter(vFundcode) & "'  AND StartWage <= " & vAmount & " AND EndWage >= " & vAmount)
            Else
                vRsTemp = cls00Connection.getDataSet("SELECT Description FROM m22Fund WHERE Fundcode = '" & cls00Regional.String_Filter(vFundcode) & "' ")
            End If
            If RowCount(vRsTemp) <= 0 Then
                m22Fund_Description = ""
            Else
                m22Fund_Description = GetDsValue(vRsTemp, "Description")
            End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish NO USE m22Allowance CHECK BOX  ,USE EMPALLOWANCE CHECK BOX
    Function m22Allowance_CPF(ByVal vAllowancecode As String) As Boolean
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("SELECT CPF FROM m22Allowance WHERE Allowancecode = '" & cls00Regional.String_Filter(vAllowancecode) & "'")
        If RowCount(ds) <= 0 Then
            m22Allowance_CPF = False
        Else
            If DBNull2False(ds.Tables(0).Rows(0)!CPF) = False Then
                m22Allowance_CPF = False
            Else
                m22Allowance_CPF = DBNull2False(ds.Tables(0).Rows(0)!CPF)
            End If
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    'finish
    Function m22PayrollType_CpfLimitYN(ByVal vTYPE As String) As String
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("SELECT CpfLimitYN FROM m22PayrollType WHERE " & _
                "Type = '" & cls00Regional.String_Filter(vTYPE) & "' ")
        If RowCount(ds) <= 0 Then
            m22PayrollType_CpfLimitYN = ""
        Else
            m22PayrollType_CpfLimitYN = GetDsValue(ds, "CpfLimitYN")
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    'finish
    Public Sub m22Payroll_CPF(ByVal vStaffID As String, ByRef vCPFbase_YesLimit As Double, ByRef vCPFbase_NoLimit As Double, _
    ByRef vCpfEmployee As Double, ByRef vCpfEmployer As Double, ByRef vUpperLimit As Double, ByVal vCpfSub As String, ByVal vPeriod As String, ByVal vDateFrom As Date, ByVal vDateTo As Date, _
    Optional ByVal vBasicPay As Double = 0, Optional ByVal vStatus As String = "")
        Dim vRsTemp As New DataSet
        Dim vCPFBase As Double
        If vCpfSub = "" Then Exit Sub

        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22CPF A,M22CPFHEADER B WHERE A.REFSQLCODE=B.CODE and A.CPFsub = '" & _
            cls00Regional.String_Filter(vCpfSub) & "' AND B.CalPeriodFrom<='" & vPeriod & "' and B.CalPeriodTo>='" & vPeriod & "' ")
        If RowCount(vRsTemp) <= 0 Then Exit Sub

        '/-- Andrew 24/07/07 --/
        'Base on new CPF chart, include calculation for the new fields added
        '[/ANDREW] 301208 1602 ST200812-000045 Rounding for vCpfEmployer should not be 2 decimals, should be rounding to nearest Dollars. Change the rounding from 2 decimals to 0 decimals.
        With vRsTemp
            vUpperLimit = Val(GetDsValue(vRsTemp, "UpperLimit"))
            If vUpperLimit > 0 Then             'Check CPF Upper Limit for the part under limit
                If vCPFbase_YesLimit > vUpperLimit Then vCPFbase_YesLimit = vUpperLimit
            End If
            vCPFBase = vCPFbase_YesLimit + vCPFbase_NoLimit

            If vCPFBase <= Val(GetDsValue(vRsTemp, "Wage1Less")) Then
                Exit Sub

            ElseIf vCPFBase > Val(GetDsValue(vRsTemp, "Wage2Greater")) And vCPFBase <= Val(GetDsValue(vRsTemp, "Wage2Less")) Then
                If Val(GetDsValue(vRsTemp, "StartAge")) < 35 Then
                    vCpfEmployer = vCPFBase * Val(GetDsValue(vRsTemp, "Emp2")) / 100
                Else
                    vCpfEmployer = (vCPFBase - Val(GetDsValue(vRsTemp, "Emp2a2"))) * Val(GetDsValue(vRsTemp, "Emp2"))
                End If
                vCpfEmployee = vCPFBase * Val(GetDsValue(vRsTemp, "Amt2")) / 100

            ElseIf vCPFBase > Val(GetDsValue(vRsTemp, "Wage3Greater")) And vCPFBase <= Val(GetDsValue(vRsTemp, "Wage3Less")) Then
                If Val(GetDsValue(vRsTemp, "StartAge")) < 35 Then
                    vCpfEmployer = vCPFBase * Val(GetDsValue(vRsTemp, "Emp3a")) / 100
                Else
                    vCpfEmployer = (vCPFBase - Val(GetDsValue(vRsTemp, "Emp3a2"))) * Val(GetDsValue(vRsTemp, "Emp3a"))
                End If

                If Val(GetDsValue(vRsTemp, "Emp3b1")) > 0 And Val(GetDsValue(vRsTemp, "Emp3b2")) > 0 Then
                    vCpfEmployer = Math.Round(vCpfEmployer + (vCPFBase - Val(GetDsValue(vRsTemp, "Emp3b2"))) _
                        * Val(GetDsValue(vRsTemp, "Emp3b1")) + vpMini, 0)
                End If

                If Val(GetDsValue(vRsTemp, "Amt3b1")) > 0 And Val(GetDsValue(vRsTemp, "Amt3b2")) > 0 Then
                    vCpfEmployee = Int((vCPFBase - Val(GetDsValue(vRsTemp, "Amt3b2"))) _
                        * Val(GetDsValue(vRsTemp, "Amt3b1")))
                End If
            ElseIf vCPFBase > Val(GetDsValue(vRsTemp, "Wage4Greater")) And vCPFBase <= Val(GetDsValue(vRsTemp, "Wage4Less")) Then
                If Val(GetDsValue(vRsTemp, "StartAge")) < 35 Then
                    vCpfEmployer = vCPFBase * Val(GetDsValue(vRsTemp, "Emp4a1")) / 100
                Else
                    vCpfEmployer = (vCPFBase - Val(GetDsValue(vRsTemp, "Emp4a3"))) * Val(GetDsValue(vRsTemp, "Emp4a2")) _
                        + Val(GetDsValue(vRsTemp, "Emp4a1"))
                End If

                If Val(GetDsValue(vRsTemp, "Emp4b")) > 0 And Val(GetDsValue(vRsTemp, "Emp4b2")) > 0 And Val(GetDsValue(vRsTemp, "Emp4b3")) > 0 Then
                    vCpfEmployer = Math.Round(vCpfEmployer + (vCPFBase - Val(GetDsValue(vRsTemp, "Emp4b3"))) _
                        * Val(GetDsValue(vRsTemp, "Emp4b2")) + Val(GetDsValue(vRsTemp, "Emp4b")) + vpMini, 0)
                End If

                If Val(GetDsValue(vRsTemp, "Amt4b")) > 0 And Val(GetDsValue(vRsTemp, "Amt4b2")) > 0 And Val(GetDsValue(vRsTemp, "Amt4b3")) > 0 Then
                    vCpfEmployee = Int((vCPFBase - Val(GetDsValue(vRsTemp, "Amt4b3"))) _
                    * Val(GetDsValue(vRsTemp, "Amt4b2")) + Val(GetDsValue(vRsTemp, "Amt4b")))
                End If

            ElseIf vCPFBase > Val(GetDsValue(vRsTemp, "Wage5Greater")) And vCPFBase <= Val(GetDsValue(vRsTemp, "Wage5Less")) Then
                If Val(GetDsValue(vRsTemp, "StartAge")) < 35 Then
                    vCpfEmployer = vCPFBase * Val(GetDsValue(vRsTemp, "Emp5a1")) / 100
                Else
                    vCpfEmployer = (vCPFBase - Val(GetDsValue(vRsTemp, "Emp5a3"))) _
                        * Val(GetDsValue(vRsTemp, "Emp5a2")) + Val(GetDsValue(vRsTemp, "Emp5a1"))
                End If

                If Val(GetDsValue(vRsTemp, "Emp5b1")) > 0 And Val(GetDsValue(vRsTemp, "Emp5b2")) > 0 And Val(GetDsValue(vRsTemp, "Emp5b3")) > 0 Then
                    vCpfEmployer = Math.Round(vCpfEmployer + (vCPFBase - Val(GetDsValue(vRsTemp, "Emp5b3"))) _
                        * Val(GetDsValue(vRsTemp, "Emp5b2")) + Val(GetDsValue(vRsTemp, "Emp5b1")) + vpMini, 0)
                End If

                If Val(GetDsValue(vRsTemp, "Amt5b1")) > 0 And Val(GetDsValue(vRsTemp, "Amt5b2")) > 0 And Val(GetDsValue(vRsTemp, "Amt5b3")) Then
                    vCpfEmployee = Int((vCPFBase - Val(GetDsValue(vRsTemp, "Amt5b3"))) _
                        * Val(GetDsValue(vRsTemp, "Amt5b2")) + Val(GetDsValue(vRsTemp, "Amt5b1")))
                End If
            ElseIf (vCPFBase > Val(GetDsValue(vRsTemp, "Wage6Greater")) And vBasicPay <= Val(GetDsValue(vRsTemp, "Wage6Greater"))) Or (vCPFBase <= Val(GetDsValue(vRsTemp, "Wage6Greater")) And vBasicPay > Val(GetDsValue(vRsTemp, "Wage6Greater")) And vStatus <> "TOT") Or (vCPFBase > Val(GetDsValue(vRsTemp, "Wage6Greater")) And vBasicPay > Val(GetDsValue(vRsTemp, "Wage6Greater"))) Then
                vCpfEmployer = vCPFBase * Val(GetDsValue(vRsTemp, "Emp6b")) / 100
                vCpfEmployee = vCPFBase * Val(GetDsValue(vRsTemp, "Amt6b")) / 100
            Else
                Exit Sub
            End If

            vCpfEmployee = Int(vCpfEmployee)
            vCpfEmployer = Math.Round(vCpfEmployer, 0) - vCpfEmployee
        End With
    End Sub
    'finish
    Private Sub m22PayrollCycleDet_Insert(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal vEntryDate As String, _
    ByVal vTYPE As String, ByVal vRefCode As String, ByVal vDescription As String, ByVal vQty As Double, ByVal vRate As Double, _
    ByVal vAmount As Double, ByVal vCPFBase As Double, ByVal vRefMon As String, ByVal vLedgerCode As String, ByVal vSubLedger As String, _
    Optional ByVal vNotes As String = "", Optional ByVal vCpfEmployee As Double = 0, Optional ByVal vCpfEmployer As Double = 0, _
    Optional ByVal vSDLbase As Double = 0, Optional ByVal vBasicDetCode As Double = 0)

        If IsDate(vEntryDate) Then
            vEntryDate = " CONVERT(DateTime,'" & vEntryDate & "',103) "
        End If

        cls00Connection.UpdateData("INSERT INTO m22PayrollCycleDet (StaffID,Period,Cycle,EntryDate,Type,RefCode,Description,Qty,Rate, Amount,CPFbase,Notes,CPFemployee,CPFemployer,SDLbase,BasicDetCode,GenerateMethod,RefMon,LedgerCode,SubLedger) VALUES ( " & _
            "'" & cls00Regional.String_Filter(vStaffID) & "', " & "'" & cls00Regional.String_Filter(vPeriod) & "', " & "'" & cls00Regional.String_Filter(vCycle) & "', " & vEntryDate & "," & "'" & cls00Regional.String_Filter(vTYPE) & "', " & _
            "'" & cls00Regional.String_Filter(vRefCode) & "', " & "'" & cls00Regional.String_Filter(vDescription) & "', " & vQty & "," & vRate & "," & vAmount & "," & vCPFBase & "," & "'" & cls00Regional.String_Filter(vNotes) & "', " & _
            vCpfEmployee & "," & vCpfEmployer & "," & vSDLbase & "," & vBasicDetCode & "," & "'AUTO','" & cls00Regional.String_Filter(vRefMon) & "','" & cls00Regional.String_Filter(vLedgerCode) & "','" & cls00Regional.String_Filter(vSubLedger) & "')", vpRecordsAffected)
        If vpRecordsAffected <> 1 Then
            MsgBox("Insert m22PayrollCycleDet error !")
        End If
    End Sub
    'finish
    Private Sub m22PayrollCycleDet_InsertBasic(ByVal vStaffID As String, ByVal vPeriod As String, _
        ByVal vCycle As String, ByVal vDateFrom As Date, ByVal vDateTo As Date, ByVal vCpfSub As String, Optional ByVal vBasic As Double = 0)

        Dim vRs22BasicDet As New DataSet
        vRs22BasicDet = cls00Connection.getDataSet("SELECT A.*,B.Reasons FROM m22BasicDet A, m17Leave B " & _
            "WHERE A.Reference=B.ApplicationID AND B.Status='A' AND " & _
            "A.StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
            "A.Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " & _
            "A.Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")

        With vRs22BasicDet
            For i = 0 To RowCount(vRs22BasicDet) - 1
                Dim LNcpfBase As Double, LNcpfEmployee As Double, LNcpfEmployer As Double, _
                                LNcpfLimit As Double
                LNcpfBase = Val(GetDsValue(vRs22BasicDet, "Total", i))

                'This is only a rough checking for CPF Limit,
                'The final checking happens when calculating the Staff's nett pay

                If m22PayrollType_CpfLimitYN("BASIC") = "N" Then
                    Call m22Payroll_CPF(vStaffID, 0, LNcpfBase, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, vCpfSub, vPeriod, vDateFrom, vDateTo, vBasic)
                Else
                    Call m22Payroll_CPF(vStaffID, LNcpfBase, 0, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, vCpfSub, vPeriod, vDateFrom, vDateTo, vBasic)
                End If

                Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, _
                Now, "BASIC", Left(GetDsValue(vRs22BasicDet, "Reference", i), 20), Left(GetDsValue(vRs22BasicDet, "Reasons", i), 50), 1, _
                Val(GetDsValue(vRs22BasicDet, "Total", i)), Val(GetDsValue(vRs22BasicDet, "Total", i)), _
                LNcpfBase, "", "", "", LNcpfEmployee, LNcpfEmployer, , Val(GetDsValue(vRs22BasicDet, "code", i)))
            Next i
        End With
    End Sub
    'finish
    Private Sub m22PayrollCycle_AnnualLimit(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Ds22PayRevision As DataSet, ByVal vDateFrom As Date, ByVal vDateTo As Date)

        Dim vRsTemp As New DataSet
        Dim LNperiod As Double, LNcpf As Double, LNcpf2 As Double, LNcpfLimit As Double
        Dim LNannualLimit As Double, LNadditional As Double
        Dim LNcpfEmployee As Double, LNcpfEmployer As Double

        LNperiod = Left(vPeriod, 4)
        'Retreive SUM of OriCpfBase which <= period
        vRsTemp = cls00Connection.getDataSet("SELECT SUM(OriCpfBase) As nCpf FROM m22PayrollCycle " & _
            "WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
            "Period LIKE '" & LNperiod & "%' AND " & _
            "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' AND " & _
            "Period <= '" & cls00Regional.String_Filter(vPeriod) & "' ")

        If RowCount(vRsTemp) > 0 Then
            LNcpf = Val(GetDsValue(vRsTemp, "nCpf"))
        End If
        vRsTemp.Clear()
        'Retreive second SUM of OriCpfBase which < period
        vRsTemp = cls00Connection.getDataSet("SELECT SUM(OriCpfBase) As nCpf2 FROM m22PayrollCycle " & _
            "WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
            "Period LIKE '" & LNperiod & "%' AND " & _
            "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' AND " & _
            "Period < '" & cls00Regional.String_Filter(vPeriod) & "' ")

        If RowCount(vRsTemp) > 0 Then
            LNcpf2 = Val(GetDsValue(vRsTemp, "nCpf2"))
        End If
        vRsTemp.Clear()


        LNcpfLimit = m22CPF_UpperLimit(vStaffID, vPeriod, Ds22PayRevision)
        LNannualLimit = LNcpfLimit * 17

        If LNcpf < LNannualLimit Or LNannualLimit = 0 Then Exit Sub

        LNcpf2 = LNannualLimit - LNcpf2

        'Ordinary Wages
        If LNcpf2 < LNcpfLimit Then
            Call m22Payroll_CPF(vStaffID, LNcpf2, 0, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, LNcpf2, vPeriod, vDateFrom, vDateTo)

            'Update m22PayrollCycleDet
            Call m22PayrollCycleDet_UpdateCPF(vStaffID, vPeriod, vCycle, "BASIC", LNcpf2, LNcpfEmployee, LNcpfEmployer)
        End If

        LNcpf2 = LNcpf2 - LNcpfLimit
        LNadditional = (m22PayrollCycle_CPFBase(vStaffID, vPeriod, vCycle) - LNcpfLimit)

        'Additional Wages
        If LNcpf2 < LNadditional Then

            If m22PayrollType_CpfLimitYN("BONUS") = "N" Then
                Call m22Payroll_CPF(vStaffID, 0, LNcpf2, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, LNcpf2, vPeriod, vDateFrom, vDateTo)
            Else
                Call m22Payroll_CPF(vStaffID, LNcpf2, 0, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, LNcpf2, vPeriod, vDateFrom, vDateTo)
            End If

            'Update m22PayrollCycleDet
            Call m22PayrollCycleDet_UpdateCPF(vStaffID, vPeriod, vCycle, "BONUS", LNcpf2, LNcpfEmployee, LNcpfEmployer)
        End If

        'Update m22PayrollCycle
        Call m22PayrollCycle_UpdateCPF(vStaffID, vPeriod, vCycle, LNcpf2, LNcpfEmployee, LNcpfEmployer, Ds22PayRevision, vDateFrom, vDateTo)

    End Sub '--/
    'finish
    Sub m22PayrollCycleDet_UpdateCPF(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, _
                    ByVal vTYPE As String, ByVal vCPFBase As Double, ByVal vCpfEmployee As Double, ByVal vCpfEmployer As Double)
        cls00Connection.UpdateData("UPDATE m22PayrollCycleDet SET CPFbase = '" & vCPFBase & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' AND Type = '" & vTYPE & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycleDet SET CPFemployee = '" & vCpfEmployee & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' AND Type = '" & vTYPE & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycleDet SET CPFemployer = '" & vCpfEmployer & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' AND Type = '" & vTYPE & "' ")
    End Sub    '--/
    'finish
    Function m22PayrollCycle_CPFBase(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim vRsTemp As New DataSet

        vRsTemp = cls00Connection.getDataSet("SELECT CPFBase FROM m22PayrollCycle WHERE " & _
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " & _
                "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")

        If RowCount(vRsTemp) <= 0 Then
            m22PayrollCycle_CPFBase = ""
        Else
            m22PayrollCycle_CPFBase = GetDsValue(vRsTemp, "CPFBASE")
        End If

        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m22CPF_UpperLimit(ByVal vStaffID As String, ByVal vPeriod As String, ByVal Ds22PayRevision As DataSet) As Double
        m22CPF_UpperLimit = 0
        Dim vRsTemp As New DataSet
        Dim LScpfSub As String
        LScpfSub = GetDsValue(Ds22PayRevision, "CPFsub")
        If LScpfSub = "" Or LScpfSub = "NIL" Then Exit Function

        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22CPF A,M22CPFHEADER B WHERE A.REFSQLCODE=B.CODE and A.CPFsub = '" & _
            cls00Regional.String_Filter(LScpfSub) & "' AND B.CalPeriodFrom<='" & vPeriod & "' and B.CalPeriodTo>='" & vPeriod & "' ")
        If RowCount(vRsTemp) <= 0 Then Exit Function
        If RowCount(vRsTemp) <= 0 Then
            m22CPF_UpperLimit = ""
        Else
            m22CPF_UpperLimit = Val(GetDsValue(vRsTemp, "UpperLimit"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Sub m22PayrollCycle_UpdateCPF(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, _
                    ByVal vCPFBase As Double, ByVal vCpfEmployee As Double, ByVal vCpfEmployer As Double, ByVal Ds22PayRevision As DataSet, ByVal vDateFrom As Date, ByVal vDateTo As Date)
        Dim LNbasicPay As Double, LNfund As Double, LNallowance As Double
        Dim LNdeduction As Double, LNns As Double, LNBonus As Double, LNadhoc As Double
        Dim LNcpfBase_YesLimit As Double, LNcpfBase_NoLimit As Double, LNoriCpfBase As Double
        Dim LNcpfBase As Double, LNnettPay As Double
        Dim LNcpfEmployee As Double, LNcpfEmployer As Double, LNcpfLimit As Double
        Dim LNmeal As Double, LNtransport As Double, LNshift As Double

        Dim LNcpfSub As String = GetDsValue(Ds22PayRevision, "CPFsub")
        'Retrieve various pay info
        LNbasicPay = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "BASIC")
        LNfund = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "FUND")

        LNallowance = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE")
        LNdeduction = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "DEDUCTION")
        LNns = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "NS")
        LNBonus = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "BONUS")
        LNadhoc = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ADHOC")

        'Retreive cpf base, has or doesn't have limit and calculate cpf
        LNcpfBase_YesLimit = m22PayrollCycleDet_CPFbase(vStaffID, vPeriod, vCycle, Ds22PayRevision, "Y")
        LNcpfBase_NoLimit = m22PayrollCycleDet_CPFbase(vStaffID, vPeriod, vCycle, Ds22PayRevision, "N")
        LNcpfBase_NoLimit = m22PayrollCycleDet_CPFbaseForCpfBase(vStaffID, vPeriod, vCycle, Ds22PayRevision, "N")
        LNoriCpfBase = LNcpfBase_YesLimit + LNcpfBase_NoLimit
        Call m22Payroll_CPF(vStaffID, LNcpfBase_YesLimit, LNcpfBase_NoLimit, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, LNcpfSub, vPeriod, vDateFrom, vDateTo, LNbasicPay, "TOT")
        LNcpfBase = LNcpfBase_YesLimit + LNcpfBase_NoLimit

        'Retrieve meal, transport, shift
        LNmeal = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "MEAL")
        LNtransport = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "TRANSPORT")
        LNshift = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "SHIFT")

        LNnettPay = LNbasicPay _
                    + IIf(m03Staff_FundByEmployer(vStaffID), 0, LNfund) _
                    + LNallowance + LNdeduction + LNns + LNBonus + LNadhoc _
                    + LNmeal + LNtransport + LNshift + _
                    -LNcpfEmployee

        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET CPFbase = '" & LNcpfBase & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET CPFemployee = '" & LNcpfEmployee & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET CPFemployer = '" & LNcpfEmployer & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET NettPay = '" & LNnettPay & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET OriCpfBase = '" & LNoriCpfBase & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
    End Sub
    'finish
    Function m22PayrollCycleDet_SUM(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, Optional ByVal vTYPE As String = "", Optional ByVal vFeature As String = "", Optional ByVal vCheckIR8A As Boolean = False) As Double
        Dim vRsTemp As New DataSet, vSql As String
        vSql = "SELECT Sum(isnull(Amount,0)) as SAmount FROM m22PayrollCycleDet WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period LIKE '" & cls00Regional.String_Filter(vPeriod) & "%' AND Cycle LIKE '" & cls00Regional.String_Filter(vCycle) & "%' "
        If vTYPE <> "" Then
            vSql = vSql & " AND Type = '" & cls00Regional.String_Filter(vTYPE) & "' "
        End If

        Select Case UCase(vTYPE)
            Case "ALLOWANCE"
                If vFeature <> "" Then
                    vSql = vSql & " AND RefCode IN (SELECT AllowanceCode FROM m22empAllowance WHERE " & vFeature & " = 1) "
                End If
                If vCheckIR8A = True Then
                    vSql = vSql & " AND RefCode IN (SELECT AllowanceCode FROM m22empAllowance WHERE chkIR8A =1) "
                End If
            Case "ADHOC"
                If vFeature <> "" Then
                    vSql = vSql & " AND RefCode = '" & cls00Regional.String_Filter(vFeature) & "' "
                End If
        End Select

        vRsTemp = cls00Connection.getDataSet(vSql)

        If RowCount(vRsTemp) <= 0 Then
            m22PayrollCycleDet_SUM = 0
        Else
            m22PayrollCycleDet_SUM = Val(GetDsValue(vRsTemp, "sAmount"))
        End If

        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m22PayrollCycleDet_CPFbaseForCpfBase(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Ds22PayRevision As DataSet, _
                            Optional ByVal CpfLimitYN As String = "") As Double
        m22PayrollCycleDet_CPFbaseForCpfBase = 0
        Dim vRsTemp As New DataSet, vSql As String, vRsCPFupperLimit As New DataSet

        vSql = "SELECT Sum(CPFbase) as sCPFbase, SUM(Amount) AS TtlAmt FROM m22PayrollCycleDet WHERE " & _
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " & _
                "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' AND " & _
                "CPFBase <> 0 "
        If CpfLimitYN = "N" Then
            vSql = vSql & " AND Type IN (SELECT Type FROM m22PayrollType WHERE CpfLimitYN = 'N') "
        ElseIf CpfLimitYN = "Y" Then
            vSql = vSql & " AND Type NOT IN (SELECT Type FROM m22PayrollType WHERE CpfLimitYN = 'N') "
        End If

        vRsTemp = cls00Connection.getDataSet(vSql)

        If RowCount(vRsTemp) <= 0 Then
            m22PayrollCycleDet_CPFbaseForCpfBase = 0
        Else
            Dim LScpfSub As String = GetDsValue(Ds22PayRevision, "CPFsub")
            If LScpfSub = "" Then Exit Function

            vRsCPFupperLimit = cls00Connection.getDataSet("SELECT * FROM m22CPF A,M22CPFHEADER B WHERE A.REFSQLCODE=B.CODE and A.CPFsub = '" & _
            cls00Regional.String_Filter(LScpfSub) & "' AND B.CalPeriodFrom<='" & vPeriod & "' and B.CalPeriodTo>='" & vPeriod & "' ")

            If RowCount(vRsCPFupperLimit) <= 0 Then Exit Function

            If Val(GetDsValue(vRsTemp, "sCPFbase")) < Val(GetDsValue(vRsCPFupperLimit, "UpperLimit")) Or CpfLimitYN = "N" Then
                m22PayrollCycleDet_CPFbaseForCpfBase = Val(GetDsValue(vRsTemp, "sCPFbase"))
            Else
                m22PayrollCycleDet_CPFbaseForCpfBase = Val(GetDsValue(vRsCPFupperLimit, "UpperLimit"))
            End If
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
        vRsCPFupperLimit.Clear()
        vRsCPFupperLimit.Dispose()
    End Function
    'finish
    Function m22PayrollCycleDet_SUM_SdlBase(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        m22PayrollCycleDet_SUM_SdlBase = 0
        cls00Connection.UpdateData("UPDATE m22PayrollCycleDet SET SdlBase = 0 WHERE SdlBase IS NULL AND " & _
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " & _
                "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")
        Dim vRsTemp As New DataSet, vSql As String
        vSql = "SELECT Sum(SDLbase) as SAmount FROM m22PayrollCycleDet WHERE " & _
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " & _
                "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        vRsTemp = cls00Connection.getDataSet(vSql)
        If RowCount(vRsTemp) <= 0 Then
            m22PayrollCycleDet_SUM_SdlBase = 0
        Else
            m22PayrollCycleDet_SUM_SdlBase = Val(GetDsValue(vRsTemp, "sAmount"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m22PayrollCycleDet_Allowance_NotIr8A(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        m22PayrollCycleDet_Allowance_NotIr8A = 0
        Dim vRsTemp As New DataSet, vSql As String
        vSql = "SELECT Sum(isnull(Amount,0)) as SAmount FROM m22PayrollCycleDet WHERE " & _
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " & _
                "Period LIKE '" & cls00Regional.String_Filter(vPeriod) & "%' AND " & _
                "Cycle LIKE '" & cls00Regional.String_Filter(vCycle) & "%' AND " & _
                "Type = 'ALLOWANCE' "
        vSql = vSql & " AND RefCode IN (SELECT AllowanceCode FROM m22EmpAllowance WHERE chkIR8A = 0 AND " & _
                "(BONUS = 1 OR DIRECTOR = 1 OR TRANSPORT = 1 OR ENTERTAINMENT = 1 OR  OTHERS = 1 OR " & _
                " ADDITIONAL = 1 OR NS = 1  OR REIMBURSEMENT = 1 OR COMMISSION = 1) ) "
        ' Only for those NOT IR8A but is one of (Bonus, Director, Transport, Entertainment, Others and so on ...)
        ' This amount need to be deducted of the Allowance amount
        vRsTemp = cls00Connection.getDataSet(vSql)

        If RowCount(vRsTemp) <= 0 Then
            m22PayrollCycleDet_Allowance_NotIr8A = 0
        Else
            m22PayrollCycleDet_Allowance_NotIr8A = Val(GetDsValue(vRsTemp, "sAmount"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish no use
    Private Function m22PayrollCycle_Manual_Exist(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Boolean
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22PayrollCycle WHERE StaffId = '" & cls00Regional.String_Filter(vStaffID) & "' " & _
            "AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' " & _
            "AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' " & _
            "AND GenerateMethod = 'MAN' ")

        If RowCount(vRsTemp) > 0 Then
            m22PayrollCycle_Manual_Exist = True
        Else
            m22PayrollCycle_Manual_Exist = False
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish Already get new function
    Private Sub m22PayrollCycle_Update(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Ds22PayRevision As DataSet, ByVal vDateFrom As Date, ByVal vDateTo As Date, _
    Optional ByVal vNormalHours As Double = 0, Optional ByVal vOT1_5Hours As Double = 0, Optional ByVal OT2Hours As Double = 0, _
    Optional ByVal vNormalAmt As Double = 0, Optional ByVal vOT1_5Amt As Double = 0, Optional ByVal _
    OT2Amt As Double = 0, Optional ByVal pLateDeductAmt As Double = 0)

        Dim LNbasicPay As Double, LNsdl As Double, LNsdlBase As Double, LNfwl As Double, LNfund As Double, _
            LNallowance As Double, LNallowance_cpf As Double, LNdeduction As Double, LNns As Double, LNBonus As Double, LNadhoc As Double, _
            LNcpfEmployee As Double, LNcpfEmployer As Double, LNcpfBase As Double, _
            LNcpfBase_YesLimit As Double, LNcpfBase_NoLimit As Double, LNnettPay As Double, _
            LNbonusRef As Double, LNdirectorRef As Double, LNotRef As Double, _
            LNadditionRef As Double, LNnsRef As Double, LNreimbursementRef As Double, _
            LNtransportRef As Double, LNentertainmentRef As Double, LNcommissionRef As Double, _
            LNothersRef As Double, LNnotIr8aRef As Double, _
            LNoriCpfBase As Double, LNcpfLimit As Double, _
            LNmeal As Double, LNtransport As Double, LNshift As Double

        'Retrieve various pay info
        LNbasicPay = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "BASIC")
        LNsdl = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "SDL")
        LNsdlBase = m22PayrollCycleDet_SUM_SdlBase(vStaffID, vPeriod, vCycle)
        LNfwl = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "FWL")
        LNfund = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "FUND")

        LNallowance = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE")
        LNallowance_cpf = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "CPF")
        LNdeduction = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "DEDUCTION")
        LNns = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "NS")
        LNBonus = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "BONUS")
        LNadhoc = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ADHOC")

        'Retreive cpf base, has or doesn't have limit and calculate cpf
        LNcpfBase_YesLimit = m22PayrollCycleDet_CPFbase(vStaffID, vPeriod, vCycle, Ds22PayRevision, "Y")
        LNcpfBase_NoLimit = m22PayrollCycleDet_CPFbase(vStaffID, vPeriod, vCycle, Ds22PayRevision, "N")
        LNoriCpfBase = LNcpfBase_YesLimit + LNcpfBase_NoLimit
        Call m22Payroll_CPF(vStaffID, LNcpfBase_YesLimit, LNcpfBase_NoLimit, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, GetDsValue(Ds22PayRevision, "CpfSub"), vPeriod, vDateFrom, vDateTo, LNbasicPay, "TOT")
        LNcpfBase = LNcpfBase_YesLimit + LNcpfBase_NoLimit
        If GetDsValue(Ds22PayRevision, "CPFNo") = "" Or GetDsValue(Ds22PayRevision, "CPFNo") = "NIL" Then
            LNcpfBase = 0
        End If

        'Retrieve meal, transport, shift
        LNmeal = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "MEAL")
        LNtransport = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "TRANSPORT")
        LNshift = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "SHIFT")


        LNnettPay = LNbasicPay _
                    + IIf(m03Staff_FundByEmployer(vStaffID), 0, LNfund) _
                    + LNallowance + LNdeduction + LNns + LNBonus + LNadhoc _
                    + LNmeal + LNtransport + LNshift + _
                    -LNcpfEmployee  ' + LNsdl + LNfwl

        LNotRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ADHOC", "OT")

        LNbonusRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "BONUS", True) + LNBonus
        LNdirectorRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "DIRECTOR", True)
        LNtransportRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "TRANSPORT", True)
        LNentertainmentRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "ENTERTAINMENT", True)
        LNothersRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "OTHERS", True)
        LNnotIr8aRef = m22PayrollCycleDet_Allowance_NotIr8A(vStaffID, vPeriod, vCycle)
        ' Get the value that should not shown on IR8A form

        LNadditionRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "ADDITIONAL", True)
        LNnsRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "NS", True)
        LNreimbursementRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "REIMBURSEMENT", True)
        LNcommissionRef = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "ALLOWANCE", "COMMISSION", True)


        'If m22PayrollCycle_Manual_Exist(vStaffID, vPeriod, vCycle) = False Then
        cls00Connection.UpdateData(" update m22PayrollCycle set BasicPay=" & LNbasicPay & ",SDL=" & LNsdl & ",SDLbase=" & LNsdlBase & _
                                            ",FWL=" & LNfwl & ",Fund=" & LNfund & ",Allowance=" & LNallowance & ",Allowance_Cpf=" & LNallowance_cpf & "," & _
                                            "Deduction=" & LNdeduction & ",NS=" & LNns & ",Bonus=" & LNBonus & ",Adhoc=" & LNadhoc & _
                                            ",CPFemployee=" & LNcpfEmployee & ",CPFemployer=" & LNcpfEmployer & ",CPFbase=" & LNcpfBase & _
                                            ",OriCPFbase=" & LNoriCpfBase & ",CPFLimit=" & LNcpfLimit & ",NettPay=" & LNnettPay & _
                                            ",NormalHours=" & vNormalHours & ",OT1_5Hours=" & vOT1_5Hours & ",OT2Hours=" & OT2Hours & _
                                            ",NormalAmt=" & vNormalAmt & ",OT1_5Amt=" & vOT1_5Amt & ",OT2Amt=" & OT2Amt & "," & _
                                            "Meal=" & LNmeal & ",Transport=" & LNtransport & ",Shift=" & LNshift & ",BonusRef=" & LNbonusRef & _
                                            ",DirectorRef=" & LNdirectorRef & ",OtRef=" & LNotRef & ",AdditionRef=" & LNadditionRef & ",NSref=" & LNnsRef & _
                                            ",ReimbursementRef=" & LNreimbursementRef & ",TransportRef=" & LNtransportRef & _
                                            ",EntertainmentRef=" & LNentertainmentRef & ",CommissionRef =" & LNcommissionRef & _
                                            ",OthersRef=" & LNothersRef & ",NotIr8aRef=" & LNnotIr8aRef & ",LateDeduct=" & pLateDeductAmt & " " & _
                                            " where staffid='" & cls00Regional.String_Filter(vStaffID) & "' and period='" & cls00Regional.String_Filter(vPeriod) & "' and cycle='" & cls00Regional.String_Filter(vCycle) & "'")
        'End If
    End Sub
#End Region

#Region "New Compute Process Function"
    'finish 'this is new function for ProcessStaffPay
    Function ComputeStaffPay(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, Optional ByVal Prompt As Boolean = True) As Boolean
        ComputeStaffPay = False
        If vStaffID = "" Or vPeriod = "" Or vCycle = "" Then Exit Function
        Try
            Dim SqlStr As String = ""
            If m22PayrollCycle_Exist(vStaffID, vPeriod, vCycle) = False Then
                SqlStr = "INSERT INTO m22PayrollCycle (STAFFID,PERIOD,CYCLE)VALUES('" & cls00Regional.String_Filter(vStaffID) & "','" & cls00Regional.String_Filter(vPeriod) & "','" & cls00Regional.String_Filter(vCycle) & "')"
                cls00Connection.UpdateData(SqlStr)
                ProcessClearPay(vStaffID, vPeriod, vCycle) 'off set zero 
            Else
                ProcessClearPay(vStaffID, vPeriod, vCycle) 'off set zero 
                SqlStr = "DELETE FROM m22PayrollCycleDet WHERE STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "' "
                cls00Connection.UpdateData(SqlStr)
            End If
            ProcessErrorCode(vStaffID, vPeriod, vCycle, "")
            Dim DS As New DataSet
            'CHECK PERIOD
            Dim DateFrom As Date = Now, DateTo As Date = Now, WorkDays As Double = 0
            DS = cls00Connection.getDataSet("SELECT  * FROM m22Computation WHERE PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'")
            If RowCount(DS) > 0 Then
                DateFrom = CDate(DS.Tables(0).Rows(0)!DateFrom)
                DateTo = CDate(DS.Tables(0).Rows(0)!DateTo)
                WorkDays = Val(GetDsValue(DS, "WorkDays"))
            Else
                'SAVE EC= CAN NOT FIND COMPUTATION PERIOD AND CYCLE 
                If Prompt Then MsgBox("Cannot Find computation period and cycle")
                Exit Function
            End If
            DS.Clear()
            'CHECK STAFF
            DS = cls00Connection.getDataSet("select * from m03staff  where (Dateleft is null  or Dateleft >= convert(datetime,'01/" & Strings.Right(vPeriod, 2) & "/" & Strings.Left(vPeriod, 4) & "',103)) and DateJoin <=convert(datetime,'" & DateTo & "',103) and type<>'' and type<>'NOT APPLICABLE' AND PAYBASIS LIKE '%" & vCycle & "%' AND STAFFID='" & cls00Regional.String_Filter(vStaffID) & "'")
            If RowCount(DS) <= 0 Then
                'SAVE EC= NOT DATEJOIN  CAN NOT FIND STAFF 
                'If Prompt Then MsgBox("StaffID : " & vStaffID & "  Date Join, Date Left, Type, Pay Basis is not set correctly")
                ProcessErrorCode(vStaffID, vPeriod, vCycle, "STFF")
                Exit Function
            End If
            DS.Clear()

            If m22PayrollCycle_PeriodLockYN(vStaffID, vPeriod, vCycle) = "Y" Then
                'SAVE EC= PERIOD LOCK
                'If Prompt Then MsgBox("Period Lock")
                ProcessErrorCode(vStaffID, vPeriod, vCycle, "PERD")
                Exit Function
            End If

            'If m22PayrollCycle_GenerateMethod(vStaffID, vPeriod, vCycle) <> "MAN" And m22PayrollCycle_PeriodLockYN(vStaffID, vPeriod, vCycle) <> "Y" And  m22PayrollCycle_AdvancePayYN(vStaffID, vPeriod, vCycle) <> "Y" Then

            Dim Ds22PayRevision As New DataSet
            Ds22PayRevision = cls00Connection.getDataSet("select top 1 * from m22PayRevision where EffectPeriod<='" & cls00Regional.String_Filter(vPeriod) & "' and staffid='" & cls00Regional.String_Filter(vStaffID) & "' order by EffectPeriod desc, EffectDate DESC, EntryDate DESC")
            If RowCount(Ds22PayRevision) <= 0 Then
                'SAVE EC= NO PAY REVISION
                'If Prompt Then MsgBox("StaffID :" & vStaffID & "   No Pay Revision")
                ProcessErrorCode(vStaffID, vPeriod, vCycle, "NPR")
                'Exit Function
            End If


            Dim OrdinaryWages As Double = 0, AdditionalWages As Double = 0
            Dim OrdinaryWages_Gross As Double = 0, AdditionalWages_Gross As Double = 0
            Dim vCompute(5) As String 'StaffID Period Cycle
            vCompute(0) = vStaffID
            vCompute(1) = vPeriod
            vCompute(2) = vCycle
            vCompute(3) = DateFrom
            vCompute(4) = DateTo

            'Basic
            Dim BasicPay As Double = 0, RealBasicPayFollowCycle(2) As Double
            RealBasicPayFollowCycle(0) = 0 'Amount
            RealBasicPayFollowCycle(1) = 0 'Rate for cycle , maybe 1st 2nd or Pay
            Call Get_Compute_BasicPay(vCompute, True, Ds22PayRevision, BasicPay, RealBasicPayFollowCycle)
            OrdinaryWages = OrdinaryWages + BasicPay
            OrdinaryWages_Gross = OrdinaryWages_Gross + BasicPay

            '2.TimeSheet Late Deduct
            Dim LNlateDeductAmt As Double = m22TimeSheet_LateDeduct(vStaffID, vPeriod, vCycle)
            If LNlateDeductAmt <> 0 Then
                Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "DEDUCTION", "LATE PENALTY", "DEDUCTION AMOUNT FOR BEING LATE", 1, -LNlateDeductAmt, -LNlateDeductAmt, 0, "", "", "")
            End If
            OrdinaryWages = OrdinaryWages + (-LNlateDeductAmt)
            OrdinaryWages_Gross = OrdinaryWages_Gross + (-LNlateDeductAmt)

            '3.TimeSheet, Get OT amount from time sheet
            Dim LNotAmt As Double = m22TimeSheet_OTamt(vStaffID, vPeriod, vCycle)
            If LNotAmt <> 0 Then
                Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "OT", "OT AMOUNT", 1, LNotAmt, LNotAmt, 0, "", "", "")
            End If
            OrdinaryWages = OrdinaryWages + LNotAmt
            OrdinaryWages_Gross = OrdinaryWages_Gross + LNotAmt

            'Get NPL amount from Leave Record (No Pay Leave)
            Dim vNplDeduct As Double = 0
            If GetDsValue(Ds22PayRevision, "ComputeMethod") = "MONTHLY" Then
                Call Deduct_NPL(vCompute, True, Ds22PayRevision, WorkDays, vNplDeduct)
            End If
            OrdinaryWages = OrdinaryWages + vNplDeduct
            OrdinaryWages_Gross = OrdinaryWages_Gross + vNplDeduct

            '4.TimeSheet, Get Negative amount from time sheet
            'If LNmonthlyPay < 0 Then
            '                Call m22PayrollCycleDet_Insert(!staffid & "", txtPeriod.Text, txtCycle.Text, _
            '                    Date, "ADHOC", "DEDUCTION", "DEDUCT AMOUNT", 1, LNmonthlyPay, LNmonthlyPay, LNmonthlyPay)
            'End If

            '5.TimeSheet, Get Normal Hours, OT1_5Hours, OT2Hours from timesheet (EOF for time sheet)
            Dim LNnormalHours As Double, LNot1_5Hours As Double, LNot2Hours As Double
            Dim LNnormalAmt As Double, LNot1_5Amt As Double, LNot2Amt As Double
            Dim LNholidayHours As Double, LNholidayPayAmt As Double

            LNnormalHours = m22TimeSheet_NormalHours(vStaffID, vPeriod, vCycle)
            LNot1_5Hours = m22TimeSheet_OT1_5Hours(vStaffID, vPeriod, vCycle)
            LNot2Hours = m22TimeSheet_OT2Hours(vStaffID, vPeriod, vCycle)
            LNnormalAmt = m22TimeSheet_NormalAmt(vStaffID, vPeriod, vCycle)
            LNot1_5Amt = m22TimeSheet_OT1_5Amt(vStaffID, vPeriod, vCycle)
            LNot2Amt = m22TimeSheet_OT2Amt(vStaffID, vPeriod, vCycle)
            LNholidayHours = m22TimeSheet_HolidayHours(vStaffID, vPeriod, vCycle)
            LNholidayPayAmt = m22TimeSheet_HolidayPayAmt(vStaffID, vPeriod, vCycle)

            'Manual Hours, Leadtec is using this instead of timesheet
            'insert in the record as Adhoc (with CPF) and get the hours value also
            Call m22PayrollCycleDet_InsertManualHours(vCompute, True, LNnormalHours, LNot1_5Hours, LNot2Hours, LNnormalAmt, LNot1_5Amt, LNot2Amt)
            OrdinaryWages = OrdinaryWages + LNnormalAmt
            OrdinaryWages = OrdinaryWages + LNot1_5Amt
            OrdinaryWages = OrdinaryWages + LNot2Amt
            OrdinaryWages = OrdinaryWages + LNholidayPayAmt

            OrdinaryWages_Gross = OrdinaryWages_Gross + LNnormalAmt
            OrdinaryWages_Gross = OrdinaryWages_Gross + LNot1_5Amt
            OrdinaryWages_Gross = OrdinaryWages_Gross + LNot2Amt
            OrdinaryWages_Gross = OrdinaryWages_Gross + LNholidayPayAmt


            'Meal, Transport, Shift
            Dim LNmeal As Double, LNtransport As Double, LNshift As Double
            LNmeal = m22TimeSheet_Meal(vStaffID, vPeriod, vCycle) + m22ManualHours_Meal(vStaffID, vPeriod, vCycle)
            If LNmeal <> 0 Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "MEAL", "MEAL", "MEAL", 1, LNmeal, LNmeal, 0, "", "", "")
            LNtransport = m22TimeSheet_Transport(vStaffID, vPeriod, vCycle) + m22ManualHours_Transport(vStaffID, vPeriod, vCycle)
            If LNtransport <> 0 Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "TRANSPORT", "TRANSPORT", "TRANSPORT", 1, LNtransport, LNtransport, 0, "", "", "")
            LNshift = m22TimeSheet_Shift(vStaffID, vPeriod, vCycle) + m22ManualHours_Shift(vStaffID, vPeriod, vCycle)
            If LNshift <> 0 Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "SHIFT", "SHIFT", "SHIFT", 1, LNshift, LNshift, 0, "", "", "")


            'Allowance
            Dim LOW As Double = 0, LAW As Double = 0 'local variable OrdinaryWages ,local variable AdditionalWages
            Call Get_Compute_Allowance(vCompute, True, Ds22PayRevision, LOW, LAW) 'get the amount  AllowanceCPF and Allowance
            OrdinaryWages = OrdinaryWages + LOW
            AdditionalWages = AdditionalWages + LAW
            'Allowance for OW GROSS AMT USE
            Dim LOW_Gross As Double = 0, LAW_Gross As Double = 0 'local variable OrdinaryWages ,local variable AdditionalWages
            Call Get_Compute_Allowance_4GrossAmtUse(vCompute, False, Ds22PayRevision, LOW_Gross, LAW_Gross) 'get the amount  AllowanceCPF and Allowance
            OrdinaryWages_Gross = OrdinaryWages_Gross + LOW_Gross
            AdditionalWages_Gross = AdditionalWages_Gross + LAW_Gross

            'OW AND AW CPF CALCULATE
            Dim vComputeAmount(7) As Double
            vComputeAmount(0) = 0 'LNcpfEmployee
            vComputeAmount(1) = 0 'LNcpfEmployer
            vComputeAmount(2) = 0 'LNcpfBase
            vComputeAmount(3) = 0 'LNoriCpfBase
            vComputeAmount(4) = 0 'LNcpfLimit
            vComputeAmount(5) = OrdinaryWages 'OW
            vComputeAmount(6) = AdditionalWages 'AW

            Call Compute_m22Payroll_CPF(vCompute, Ds22PayRevision, vComputeAmount)

            'FWL
            Call Compute_FWL(vCompute, Ds22PayRevision, True)
            'FUND
            Dim vFund As Double = 0
            If vCycle = "PAY" Then
                vFund = New_Compute_Fund(vCompute, True, Ds22PayRevision, IIf(vppZpayrollFundCpf = "Y", (OrdinaryWages + AdditionalWages), (OrdinaryWages_Gross + AdditionalWages_Gross)))
                OrdinaryWages_Gross = OrdinaryWages_Gross + vFund
            End If
            'SDL
            If GetDsValue(Ds22PayRevision, "SDLYN") = "Y" And vCycle = "PAY" Then
                Call New_Compute_SDL(vCompute, True, Ds22PayRevision, IIf(vppZpayrollSdlCpf = "Y", (OrdinaryWages + AdditionalWages), (OrdinaryWages_Gross + AdditionalWages_Gross)))
            End If
        
            'UPDATE TO m22PayrollCycle
            Call Compute_m22PayrollCycle_Update(vCompute, Ds22PayRevision, vComputeAmount, RealBasicPayFollowCycle, LNnormalHours, LNot1_5Hours, LNot2Hours, LNnormalAmt, LNot1_5Amt, LNot2Amt, LNlateDeductAmt)

            'Call m22PayrollCycle_AnnualLimit(vStaffID, vPeriod, vCycle, Ds22PayRevision, DateFrom, DateTo)

            'End If
            DS.Clear()
            DS.Dispose()
            Ds22PayRevision.Clear()
            Ds22PayRevision.Dispose()
        Catch ex As Exception
            MsgBox("<z22Payroll.ProcessStaffPay> " & ex.Message)
        End Try
        ComputeStaffPay = True
    End Function
    'finish
    Sub Get_Compute_BasicPay(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByVal Ds22PayRevision As DataSet, ByRef vBasicPay As Double, ByRef vRealBasicPayFollowCycle() As Double)
        vBasicPay = 0
        If RowCount(Ds22PayRevision) <= 0 Then Exit Sub
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        'Prepare the dates for Calculation of the Partial Payment & Partial FWL
        Dim LDstartDate As Date, LDendDate As Date
        Dim LDdatefrom As Date, LDdateto As Date
        Dim DsStaff As New DataSet
        DsStaff = cls00Connection.getDataSet("select * from m03staff where staffid='" & cls00Regional.String_Filter(vStaffID) & "'")
        LDdatefrom = CDate(vDateFrom)
        LDdateto = CDate(vDateTo)
        LDstartDate = CDate("31/12/2099")
        LDendDate = CDate("01/01/1900")
        If Not DsStaff.Tables(0).Rows(0)!DateJoin Is Nothing Or Not DsStaff.Tables(0).Rows(0)!DateLeft Is Nothing Then
            If IsDate(GetDsValue(DsStaff, "DateJoin")) Then
                'If CDate(GetDsValue(DsStaff, "DateJoin")) >= LDstartDate And CDate(GetDsValue(DsStaff, "DateJoin")) <= LDendDate Then
                LDstartDate = CDate(GetDsValue(DsStaff, "DateJoin"))
                'End If
            End If
            If IsDate(GetDsValue(DsStaff, "DateLeft")) Then
                'If CDate(GetDsValue(DsStaff, "DateLeft")) >= LDstartDate And CDate(GetDsValue(DsStaff, "DateLeft")) <= LDendDate Then
                LDendDate = CDate(GetDsValue(DsStaff, "DateLeft"))
                'End If
            End If
        End If

        If UCase(GetDsValue(DsStaff, "PayBasis")) Like "*" & UCase(vCycle) & "*" Then
            Dim LNbasic As Double = 0 ', LNtrueCPFbase As Double = 0, LNcpfEmployee As Double = 0, LNcpfEmployer As Double = 0, LNcpfLimit As Double = 0
            'Dim LNcpfSub As String = GetDsValue(Ds22PayRevision, "CPFsub")
            'Dim LNcpfNo As String = GetDsValue(Ds22PayRevision, "CPFNo")

            If UCase(GetDsValue(Ds22PayRevision, "paycompute")) = "MOM-SING" Then

                LNbasic = Val(GetDsValue(Ds22PayRevision, "BasicPay"))
                vRealBasicPayFollowCycle(0) = LNbasic / (Val(GetDsValue(DsStaff, "PayBasis")) + 1)

                'If vppZpayrollPartialCal <> "N" And (Not DsStaff.Tables(0).Rows(0)!DateJoin Is Nothing Or Not DsStaff.Tables(0).Rows(0)!DateLeft Is Nothing) Then

                If (LDstartDate > LDdatefrom And LDstartDate <= LDdateto) Or (LDendDate < LDdateto And LDendDate >= LDdatefrom) Then
                    Dim Ds22PayrollSumm As New DataSet
                    Ds22PayrollSumm = cls00Connection.getDataSet("select * from m22PayrollCycle where staffid='" & cls00Regional.String_Filter(vStaffID) & "' and period='" & cls00Regional.String_Filter(vPeriod) & "' and cycle='" & cls00Regional.String_Filter(vCycle) & "' ")
                    Dim WorkDaysActual As Double = Val(GetDsValue(Ds22PayrollSumm, "WorkDays"))
                    Ds22PayrollSumm.Clear()
                    Ds22PayrollSumm.Dispose()

                    Dim Ds22PayrollPeriod As New DataSet
                    Ds22PayrollPeriod = cls00Connection.getDataSet("select * from m22Computation where period='" & cls00Regional.String_Filter(vPeriod) & "' and cycle='" & cls00Regional.String_Filter(vCycle) & "'")
                    Dim WorkDays As Double = Val(GetDsValue(Ds22PayrollPeriod, "WorkDays"))
                    Ds22PayrollPeriod.Clear()
                    Ds22PayrollPeriod.Dispose()
                    vRealBasicPayFollowCycle(0) = cls00Regional.Number_Round((LNbasic * WorkDaysActual / WorkDays) / (Val(GetDsValue(DsStaff, "PayBasis")) + 1), 2)
                End If
            Else
                LNbasic = Val(GetDsValue(Ds22PayRevision, "BasicPay"))
                vRealBasicPayFollowCycle(0) = LNbasic / (Val(GetDsValue(DsStaff, "PayBasis")) + 1)
                'If vppZpayrollPartialCal <> "N" And (Not DsStaff.Tables(0).Rows(0)!DateJoin Is Nothing Or Not DsStaff.Tables(0).Rows(0)!DateLeft Is Nothing) Then
                If (LDstartDate > LDdatefrom And LDstartDate <= LDdateto) Or (LDendDate < LDdateto And LDendDate >= LDdatefrom) Then
                    vRealBasicPayFollowCycle(0) = cls00Regional.Number_Round(LNbasic * (DateDiff(DateInterval.Day, LDstartDate, LDendDate) + 1) / (DateDiff(DateInterval.Day, LDdatefrom, LDdateto) + 1) / (Val(GetDsValue(DsStaff, "PayBasis")) + 1), 2)
                End If
            End If

            '1, Time Sheet, Consider NULL data
            Call m22TimeSheet_ReplaceNULL(vStaffID, vPeriod, vCycle)
            '2, Time Sheet, For Daily Worker, get Monthly Pay(Normal Hour) as basic
            Dim LNmonthlyPay As Double = m22TimeSheet_MonthlyPay(vStaffID, vPeriod, vCycle)
            If LNmonthlyPay <> 0 And GetDsValue(Ds22PayRevision, "ComputeMethod") & "" = "DAILY" Then
                LNbasic = LNmonthlyPay
                vRealBasicPayFollowCycle(0) = LNmonthlyPay
            End If

            'If LNcpfNo = "" Or LNcpfNo = "NIL" Then
            '    LNtrueCPFbase = 0
            'Else
            '    LNtrueCPFbase = LNbasic
            'End If
            'use or not ? 'If GetDsValue(Ds22PayRevision, "cpfgroup") <> "" And GetDsValue(Ds22PayRevision, "cpfsub") <> "" Then LNtrueCPFbase = LNbasic 
            'Call m22Payroll_CPF(vStaffID, LNtrueCPFbase, 0, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, LNcpfSub, vPeriod, vDateFrom, vDateTo, LNbasic, "OW")
            If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, "BASIC", "BASIC", "BASIC SALARY", 1, vRealBasicPayFollowCycle(0), vRealBasicPayFollowCycle(0), 0, "", "", "")
            'Call m22PayrollCycleDet_InsertBasic(vStaffID, vPeriod, vCycle, vDateFrom, vDateTo, LNcpfSub, LNbasic)
            vBasicPay = LNbasic
            vRealBasicPayFollowCycle(1) = vRealBasicPayFollowCycle(0) / vBasicPay ' To get the Rate 1st 2nd or pay Cycle basic amount  for base basic amount
        End If

    End Sub
    'finish
    Private Sub m22TimeSheet_ReplaceNULL(ByVal vStaffID As String, _
    ByVal vPeriod As String, ByVal vCycle As String)
        Dim LScon As String
        LScon = " AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' " & " AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' " & " AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET Meal = 0 WHERE Meal IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET Transport = 0 WHERE Transport IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET Shift = 0 WHERE Shift IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET FNormalHours = 0 WHERE FNormalHours IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET FNormalAmt = 0 WHERE FNormalAmt IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET FOT1_5Hours = 0 WHERE FOT1_5Hours IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET FOT1_5Amt = 0 WHERE FOT1_5Amt IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET FOT2Hours = 0 WHERE FOT2Hours IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET FOT2Amt = 0 WHERE FOT2Amt IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET HolidayHours = 0 WHERE HolidayHours IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET HolidayPayAmt = 0 WHERE HolidayPayAmt IS NULL " & LScon)
        cls00Connection.UpdateData("UPDATE m22TimeSheet SET DNormalAmt = 0 WHERE DNormalAmt IS NULL " & LScon)
    End Sub
    'finish
    Private Function m22TimeSheet_MonthlyPay(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(FNormalAmt,0)) as MonthlyPay FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' " & " AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' " & " AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_MonthlyPay = 0
        Else
            m22TimeSheet_MonthlyPay = Val(GetDsValue(vRsTemp, "MonthlyPay"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_LateDeduct(ByVal pStaffID As String, ByVal pPeriod As String, pCycle As String) As Double
        Dim LSsql As String
        LSsql = "SELECT SUM(isnull(DNormalAmt,0)) AS DeductAmt FROM m22TimeSheet WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(pStaffID) & "' " & "AND Period = '" & cls00Regional.String_Filter(pPeriod) & "' " & "AND Cycle = '" & cls00Regional.String_Filter(pCycle) & "' "
        Dim LRsTemp As New DataSet
        LRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(LRsTemp) <= 0 Then
            m22TimeSheet_LateDeduct = 0
        Else
            m22TimeSheet_LateDeduct = Val(GetDsValue(LRsTemp, "DeductAmt"))
        End If
        LRsTemp.Clear()
        LRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_OTamt(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = "SELECT SUM(isnull(FOT1_5Amt,0)+isnull(FOT2Amt,0)+isnull(HolidayPayAmt,0)) as OTamt FROM m22TimeSheet WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)

        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_OTamt = 0
        Else
            m22TimeSheet_OTamt = Val(GetDsValue(vRsTemp, "OTamt"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Sub Deduct_NPL(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByVal Ds22PayRevision As DataSet, ByVal vWorkDays As Double, ByRef vNplDeduct As Double)
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        Dim vSql As String
        If vWorkDays = 0 Then Exit Sub
        If Val(GetDsValue(Ds22PayRevision, "BasicPay")) = 0 Then Exit Sub
        vSql = "SELECT SUM(isnull(WorkDays,0)) as SDays FROM m17Leave WHERE Status = 'A' AND Category = 'LEA' AND LeaveType = 'NPL' AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Date1 >= CONVERT(DateTime,'" & vDateFrom & "',103) AND Date2 <= CONVERT(DateTime,'" & vDateTo & "',103) "

        Dim LNnplDays As Double
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(vSql)
        If RowCount(vRsTemp) <= 0 Then
            LNnplDays = 0
        Else
            LNnplDays = Val(GetDsValue(vRsTemp, "SDays"))
        End If
        Dim LNnplDeduct As Double
        If LNnplDays > 0 Then

            LNnplDeduct = -cls00Regional.Number_Round(Val(GetDsValue(Ds22PayRevision, "BasicPay")) * LNnplDays / vWorkDays, 2)
            If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "DEDUCTION", "NO PAY LEAVE DEDUCT AMOUNT FOR " & LNnplDays & " DAYS", 1, LNnplDeduct, LNnplDeduct, 0, "", "", "")
        End If
        vNplDeduct = LNnplDeduct
    End Sub
    'finish
    Private Function m22TimeSheet_NormalHours(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(FNormalHours,0)) as NormalHours FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)

        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_NormalHours = 0
        Else
            m22TimeSheet_NormalHours = Val(GetDsValue(vRsTemp, "NormalHours"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_OT1_5Hours(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(FOT1_5Hours,0)) as OT1_5Hours FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_OT1_5Hours = 0
        Else
            m22TimeSheet_OT1_5Hours = Val(GetDsValue(vRsTemp, "OT1_5Hours"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_OT2Hours(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(FOT2Hours,0)) as OT2Hours FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_OT2Hours = 0
        Else
            m22TimeSheet_OT2Hours = Val(GetDsValue(vRsTemp, "OT2Hours"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_NormalAmt(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(FNormalAmt,0)) as NormalAmt FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' " & " AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' " & " AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_NormalAmt = 0
        Else
            m22TimeSheet_NormalAmt = Val(GetDsValue(vRsTemp, "NormalAmt"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_OT1_5Amt(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(FOT1_5Amt,0)) as OT1_5Amt FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_OT1_5Amt = 0
        Else
            m22TimeSheet_OT1_5Amt = Val(GetDsValue(vRsTemp, "OT1_5Amt"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_OT2Amt(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(FOT2Amt,0)) as OT2Amt FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_OT2Amt = 0
        Else
            m22TimeSheet_OT2Amt = Val(GetDsValue(vRsTemp, "OT2Amt"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_HolidayHours(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = "SELECT SUM(isnull(HolidayHours,0)) as HolidayHours FROM m22TimeSheet WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim LRsTemp As New DataSet
        LRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(LRsTemp) <= 0 Then
            m22TimeSheet_HolidayHours = 0
        Else
            m22TimeSheet_HolidayHours = Val(GetDsValue(LRsTemp, "HolidayHours"))
        End If
        LRsTemp.Clear()
        LRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_HolidayPayAmt(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = "SELECT SUM(isnull(HolidayPayAmt,0)) as HolidayPayAmt FROM m22TimeSheet WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim LRsTemp As New DataSet
        LRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(LRsTemp) <= 0 Then
            m22TimeSheet_HolidayPayAmt = 0
        Else
            m22TimeSheet_HolidayPayAmt = Val(GetDsValue(LRsTemp, "HolidayPayAmt"))
        End If
        LRsTemp.Clear()
        LRsTemp.Dispose()
    End Function
    'finish
    Private Sub m22PayrollCycleDet_InsertManualHours(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByRef vNormalHours As Double, ByRef vOT1_5Hours As Double, ByRef vOT2Hours As Double, ByRef vNormalAmt As Double, ByRef vOT1_5Amt As Double, ByRef vOT2Amt As Double)
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)

        Dim vRs22ManualHours As New DataSet
        vRs22ManualHours = cls00Connection.getDataSet("SELECT * FROM m22ManualHours WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND (Period = '" & cls00Regional.String_Filter(vPeriod) & "' or Period = '' or Period IS NULL) AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")
        For i = 0 To RowCount(vRs22ManualHours) - 1
            If Val(GetDsValue(vRs22ManualHours, "NormalAmount", i)) <> 0 Then
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "Normal Hours", "Normal hours amount", Val(GetDsValue(vRs22ManualHours, "NormalHours", i)), Val(GetDsValue(vRs22ManualHours, "NormalRate", i)), Val(GetDsValue(vRs22ManualHours, "NormalAmount", i)), 0, GetDsValue(vRs22ManualHours, "Remarks", i), "", "")
            End If

            If Val(GetDsValue(vRs22ManualHours, "OT1_5Amount", i)) <> 0 Then
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "OT", "OT 1.5 hours amount" & "(" & Val(GetDsValue(vRs22ManualHours, "OT1_5Hours", i)) & " Hrs, @ " & Val(GetDsValue(vRs22ManualHours, "OT1_5Rate", i)) & ")", _
            Val(GetDsValue(vRs22ManualHours, "OT1_5Hours", i)), Val(GetDsValue(vRs22ManualHours, "OT1_5Rate", i)), Val(GetDsValue(vRs22ManualHours, "OT1_5Amount", i)), 0, GetDsValue(vRs22ManualHours, "Remarks", i), "", "")
            End If

            If Val(GetDsValue(vRs22ManualHours, "OT2Amount", i)) <> 0 Then
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "OT", "OT 2.0 Hours amount" & "(" & Val(GetDsValue(vRs22ManualHours, "OT2Hours", i)) & " Hrs, @ " & Val(GetDsValue(vRs22ManualHours, "OT2Rate", i)) & ")", _
            Val(GetDsValue(vRs22ManualHours, "OT2Hours", i)), Val(GetDsValue(vRs22ManualHours, "OT2Rate", i)), Val(GetDsValue(vRs22ManualHours, "OT2Amount", i)), 0, GetDsValue(vRs22ManualHours, "Remarks", i), "", "")
            End If

            vNormalHours = vNormalHours + Val(GetDsValue(vRs22ManualHours, "NormalHours", i))
            vOT1_5Hours = vOT1_5Hours + Val(GetDsValue(vRs22ManualHours, "OT1_5Hours", i))
            vOT2Hours = vOT2Hours + Val(GetDsValue(vRs22ManualHours, "OT2Hours", i))

            vNormalAmt = vNormalAmt + Val(GetDsValue(vRs22ManualHours, "NormalAmount", i))
            vOT1_5Amt = vOT1_5Amt + Val(GetDsValue(vRs22ManualHours, "OT1_5Amount", i))
            vOT2Amt = vOT2Amt + Val(GetDsValue(vRs22ManualHours, "OT2Amount", i))
        Next
        vRs22ManualHours.Clear()
        vRs22ManualHours.Dispose()
    End Sub
    'finish
    Private Function m22TimeSheet_Meal(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(Meal,0)) as Meal FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_Meal = 0
        Else
            m22TimeSheet_Meal = Val(GetDsValue(vRsTemp, "Meal"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22ManualHours_Meal(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(Meal,0)) as Meal FROM m22ManualHours  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22ManualHours_Meal = 0
        Else
            m22ManualHours_Meal = Val(GetDsValue(vRsTemp, "Meal"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_Transport(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(Transport,0)) as Transport FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_Transport = 0
        Else
            m22TimeSheet_Transport = Val(GetDsValue(vRsTemp, "Transport"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22ManualHours_Transport(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(Transport,0)) as Transport FROM m22ManualHours  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22ManualHours_Transport = 0
        Else
            m22ManualHours_Transport = Val(GetDsValue(vRsTemp, "Transport"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_Shift(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(isnull(Shift,0)) as Shift FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_Shift = 0
        Else
            m22TimeSheet_Shift = Val(GetDsValue(vRsTemp, "Shift"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finihs
    Private Function m22ManualHours_Shift(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String
        LSsql = " SELECT SUM(Shift) as Shift FROM m22ManualHours  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22ManualHours_Shift = 0
        Else
            m22ManualHours_Shift = Val(GetDsValue(vRsTemp, "Shift"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m22FWL_DailyLevy(vFWLcode As String) As Double
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22FWL WHERE FWLcode = '" & cls00Regional.String_Filter(vFWLcode) & "' ")
        If RowCount(vRsTemp) <= 0 Then
            m22FWL_DailyLevy = 0
        Else
            m22FWL_DailyLevy = Val(GetDsValue(vRsTemp, "DailyLevy"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m22FWL_MonthlyLevy(vFWLcode As String) As Double
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22FWL WHERE FWLcode = '" & cls00Regional.String_Filter(vFWLcode) & "'")
        If RowCount(vRsTemp) <= 0 Then
            m22FWL_MonthlyLevy = 0
        Else
            m22FWL_MonthlyLevy = Val(GetDsValue(vRsTemp, "MonthlyLevy"))
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function m22FWL_Description(vFWLcode As String) As String
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22FWL WHERE FWLcode = '" & cls00Regional.String_Filter(vFWLcode) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m22FWL_Description = ""
            Else
                m22FWL_Description = GetDsValue(vRsTemp, "Description")
            End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Sub Get_Compute_Allowance(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByVal Ds22PayRevision As DataSet, ByRef vOrdinaryWages As Double, ByRef vAdditionalWages As Double)
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        Dim DS22EmpAllowance As New DataSet
        vOrdinaryWages = 0 : vAdditionalWages = 0
        DS22EmpAllowance = cls00Connection.getDataSet("select * from m22EmpAllowance where staffid='" & cls00Regional.String_Filter(vStaffID) & "' and (period='" & cls00Regional.String_Filter(vPeriod) & "' or period ='' or period is null) and cycle='" & cls00Regional.String_Filter(vCycle) & "'")
        If RowCount(DS22EmpAllowance) > 0 Then
            For i = 0 To RowCount(DS22EmpAllowance) - 1
                Dim BooleanCPF As Boolean = DBNull2False(DS22EmpAllowance.Tables(0).Rows(i)!CPF)
                Dim BooleanAdditional As Boolean = DBNull2False(DS22EmpAllowance.Tables(0).Rows(i)!Additional)

                If BooleanCPF = True And BooleanAdditional = True Then
                    vAdditionalWages = vAdditionalWages + Val(GetDsValue(DS22EmpAllowance, "Amount", i))
                ElseIf BooleanCPF = True And BooleanAdditional = False Then
                    vOrdinaryWages = vOrdinaryWages + Val(GetDsValue(DS22EmpAllowance, "Amount", i))
                Else
                    'nothing 
                End If
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, "ALLOWANCE", GetDsValue(DS22EmpAllowance, "AllowanceCode", i), GetDsValue(DS22EmpAllowance, "Description", i), 1, _
                                                       Val(GetDsValue(DS22EmpAllowance, "Amount", i)), Val(GetDsValue(DS22EmpAllowance, "Amount", i)), 0, GetDsValue(DS22EmpAllowance, "reftype", i), GetDsValue(DS22EmpAllowance, "ledgercode", i), _
                                                       GetDsValue(DS22EmpAllowance, "subledgercode", i), GetDsValue(DS22EmpAllowance, "note", i))
            Next i
            DS22EmpAllowance.Clear()
            DS22EmpAllowance.Dispose()
        End If
    End Sub
    'finish
    Sub Get_Compute_Allowance_4GrossAmtUse(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByVal Ds22PayRevision As DataSet, ByRef vOrdinaryWages As Double, ByRef vAdditionalWages As Double)
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        Dim DS22EmpAllowance As New DataSet
        vOrdinaryWages = 0 : vAdditionalWages = 0
        DS22EmpAllowance = cls00Connection.getDataSet("select * from m22EmpAllowance where staffid='" & cls00Regional.String_Filter(vStaffID) & "' and (period='" & cls00Regional.String_Filter(vPeriod) & "' or period ='' or period is null) and cycle='" & cls00Regional.String_Filter(vCycle) & "'")
        If RowCount(DS22EmpAllowance) > 0 Then
            For i = 0 To RowCount(DS22EmpAllowance) - 1
                Dim BooleanAdditional As Boolean = DBNull2False(DS22EmpAllowance.Tables(0).Rows(i)!Additional)

                If BooleanAdditional = True Then
                    vAdditionalWages = vAdditionalWages + Val(GetDsValue(DS22EmpAllowance, "Amount", i))
                ElseIf BooleanAdditional = False Then
                    vOrdinaryWages = vOrdinaryWages + Val(GetDsValue(DS22EmpAllowance, "Amount", i))
                Else
                    'nothing 
                End If
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, "ALLOWANCE", GetDsValue(DS22EmpAllowance, "AllowanceCode", i), GetDsValue(DS22EmpAllowance, "Description", i), 1, _
                                                       Val(GetDsValue(DS22EmpAllowance, "Amount", i)), Val(GetDsValue(DS22EmpAllowance, "Amount", i)), 0, GetDsValue(DS22EmpAllowance, "reftype", i), GetDsValue(DS22EmpAllowance, "ledgercode", i), _
                                                       GetDsValue(DS22EmpAllowance, "subledgercode", i), GetDsValue(DS22EmpAllowance, "note", i))
            Next i
            DS22EmpAllowance.Clear()
            DS22EmpAllowance.Dispose()
        End If
    End Sub
    'finish
    Private Sub Compute_m22PayrollCycle_Update(ByVal vCompute() As String, ByVal Ds22PayRevision As DataSet, ByVal vComputeAmount() As Double, ByRef vRealBasicPayFollowCycle() As Double, _
    Optional ByVal vNormalHours As Double = 0, Optional ByVal vOT1_5Hours As Double = 0, Optional ByVal OT2Hours As Double = 0, _
    Optional ByVal vNormalAmt As Double = 0, Optional ByVal vOT1_5Amt As Double = 0, Optional ByVal OT2Amt As Double = 0, Optional ByVal pLateDeductAmt As Double = 0)
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        Dim LNcpfEmployee As Double = Int(vComputeAmount(0) * vRealBasicPayFollowCycle(1))
        Dim LNcpfEmployer As Double = Int(vComputeAmount(1) * vRealBasicPayFollowCycle(1))
        Dim LNcpfBase As Double = vComputeAmount(2)
        Dim LNoriCpfBase As Double = vComputeAmount(3)
        Dim LNcpfLimit As Double = vComputeAmount(4)


        Dim LNbasicPay As Double, LNsdl As Double, LNsdlBase As Double, LNfwl As Double, LNfund As Double, _
            LNallowance As Double, LNallowance_cpf As Double, LNdeduction As Double, LNns As Double, LNBonus As Double, LNadhoc As Double, _
            LNcpfBase_YesLimit As Double = 0, LNcpfBase_NoLimit As Double = 0, LNnettPay As Double, _
            LNbonusRef As Double, LNdirectorRef As Double, LNotRef As Double, _
            LNadditionRef As Double, LNnsRef As Double, LNreimbursementRef As Double, _
            LNtransportRef As Double, LNentertainmentRef As Double, LNcommissionRef As Double, _
            LNothersRef As Double, LNnotIr8aRef As Double, _
            LNmeal As Double, LNtransport As Double, LNshift As Double

        'Retrieve various pay info
        LNbasicPay = Compute_m22PayrollCycleDet_SUM(vCompute, "BASIC")
        LNsdl = Compute_m22PayrollCycleDet_SUM(vCompute, "SDL")
        LNsdlBase = m22PayrollCycleDet_SUM_SdlBase(vStaffID, vPeriod, vCycle)
        LNfwl = Compute_m22PayrollCycleDet_SUM(vCompute, "FWL")
        LNfund = Compute_m22PayrollCycleDet_SUM(vCompute, "FUND")

        LNallowance = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE")
        LNallowance_cpf = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "CPF")
        LNdeduction = Compute_m22PayrollCycleDet_SUM(vCompute, "DEDUCTION")
        LNns = Compute_m22PayrollCycleDet_SUM(vCompute, "NS")
        LNBonus = Compute_m22PayrollCycleDet_SUM(vCompute, "BONUS")
        LNadhoc = Compute_m22PayrollCycleDet_SUM(vCompute, "ADHOC")

        'Retreive cpf base, has or doesn't have limit and calculate cpf
        'LNcpfBase_YesLimit = m22PayrollCycleDet_CPFbase(vStaffID, vPeriod, vCycle, Ds22PayRevision, "Y")
        'LNcpfBase_NoLimit = m22PayrollCycleDet_CPFbase(vStaffID, vPeriod, vCycle, Ds22PayRevision, "N")
        'LNoriCpfBase = LNcpfBase_YesLimit + LNcpfBase_NoLimit
        'Call m22Payroll_CPF(vStaffID, LNcpfBase_YesLimit, LNcpfBase_NoLimit, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, GetDsValue(Ds22PayRevision, "CpfSub"), vPeriod, vDateFrom, vDateTo, LNbasicPay, "TOT")
        'LNcpfBase = LNcpfBase_YesLimit + LNcpfBase_NoLimit
        'If GetDsValue(Ds22PayRevision, "CPFNo") = "" Or GetDsValue(Ds22PayRevision, "CPFNo") = "NIL" Then
        '    LNcpfBase = 0
        'End If

        'Retrieve meal, transport, shift
        LNmeal = Compute_m22PayrollCycleDet_SUM(vCompute, "MEAL")
        LNtransport = Compute_m22PayrollCycleDet_SUM(vCompute, "TRANSPORT")
        LNshift = Compute_m22PayrollCycleDet_SUM(vCompute, "SHIFT")


        LNnettPay = LNbasicPay + IIf(m03Staff_FundByEmployer(vStaffID), 0, LNfund) + LNallowance + LNdeduction + LNns + LNBonus + LNadhoc + LNmeal + LNtransport + LNshift - LNcpfEmployee  ' + LNsdl + LNfwl

        LNotRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ADHOC", "OT")

        LNbonusRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "BONUS", True) + LNBonus
        LNdirectorRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "DIRECTOR", True)
        LNtransportRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "TRANSPORT", True)
        LNentertainmentRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "ENTERTAINMENT", True)
        LNothersRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "OTHERS", True)
        LNnotIr8aRef = m22PayrollCycleDet_Allowance_NotIr8A(vStaffID, vPeriod, vCycle)
        ' Get the value that should not shown on IR8A form
        LNadditionRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "ADDITIONAL", True)
        LNnsRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "NS", True)
        LNreimbursementRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "REIMBURSEMENT", True)
        LNcommissionRef = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "COMMISSION", True)


        'If m22PayrollCycle_Manual_Exist(vStaffID, vPeriod, vCycle) = False Then
        cls00Connection.UpdateData(" update m22PayrollCycle set BasicPay=" & LNbasicPay & ",SDL=" & LNsdl & ",SDLbase=" & LNsdlBase & _
                                            ",FWL=" & LNfwl & ",Fund=" & LNfund & ",Allowance=" & LNallowance & ",Allowance_Cpf=" & LNallowance_cpf & "," & _
                                            "Deduction=" & LNdeduction & ",NS=" & LNns & ",Bonus=" & LNBonus & ",Adhoc=" & LNadhoc & _
                                            ",CPFemployee=" & LNcpfEmployee & ",CPFemployer=" & LNcpfEmployer & ",CPFbase=" & LNcpfBase & _
                                            ",OriCPFbase=" & LNoriCpfBase & ",CPFLimit=" & LNcpfLimit & ",NettPay=" & LNnettPay & _
                                            ",NormalHours=" & vNormalHours & ",OT1_5Hours=" & vOT1_5Hours & ",OT2Hours=" & OT2Hours & _
                                            ",NormalAmt=" & vNormalAmt & ",OT1_5Amt=" & vOT1_5Amt & ",OT2Amt=" & OT2Amt & "," & _
                                            "Meal=" & LNmeal & ",Transport=" & LNtransport & ",Shift=" & LNshift & ",BonusRef=" & LNbonusRef & _
                                            ",DirectorRef=" & LNdirectorRef & ",OtRef=" & LNotRef & ",AdditionRef=" & LNadditionRef & ",NSref=" & LNnsRef & _
                                            ",ReimbursementRef=" & LNreimbursementRef & ",TransportRef=" & LNtransportRef & _
                                            ",EntertainmentRef=" & LNentertainmentRef & ",CommissionRef =" & LNcommissionRef & _
                                            ",OthersRef=" & LNothersRef & ",NotIr8aRef=" & LNnotIr8aRef & ",LateDeduct=" & pLateDeductAmt & " " & _
                                            " where staffid='" & cls00Regional.String_Filter(vStaffID) & "' and period='" & cls00Regional.String_Filter(vPeriod) & "' and cycle='" & cls00Regional.String_Filter(vCycle) & "'")
        'End If
    End Sub
    'finish
    Function Compute_m22PayrollCycleDet_SUM(ByVal vCompute() As String, Optional ByVal vTYPE As String = "", Optional ByVal vFeature As String = "", Optional ByVal vCheckIR8A As Boolean = False) As Double
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)

        Dim vRsTemp As New DataSet, vSql As String
        vSql = "SELECT Sum(isnull(Amount,0)) as SAmount FROM m22PayrollCycleDet WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period LIKE '" & cls00Regional.String_Filter(vPeriod) & "%' AND Cycle LIKE '" & cls00Regional.String_Filter(vCycle) & "%' "
        If vTYPE <> "" Then
            vSql = vSql & " AND Type = '" & cls00Regional.String_Filter(vTYPE) & "' "
        End If

        Select Case UCase(vTYPE)
            Case "ALLOWANCE"
                If vFeature <> "" Then
                    vSql = vSql & " AND RefCode IN (SELECT AllowanceCode FROM m22empAllowance WHERE " & vFeature & " = 1) "
                End If
                If vCheckIR8A = True Then
                    vSql = vSql & " AND RefCode IN (SELECT AllowanceCode FROM m22empAllowance WHERE chkIR8A =1) "
                End If
            Case "ADHOC"
                If vFeature <> "" Then
                    vSql = vSql & " AND RefCode = '" & cls00Regional.String_Filter(vFeature) & "' "
                End If
        End Select

        vRsTemp = cls00Connection.getDataSet(vSql)

        If RowCount(vRsTemp) <= 0 Then
            Compute_m22PayrollCycleDet_SUM = 0
        Else
            Compute_m22PayrollCycleDet_SUM = Val(GetDsValue(vRsTemp, "sAmount"))
        End If

        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function
    'finish
    Function New_Compute_Fund(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByVal Ds22PayRevision As DataSet, ByVal OWAW_GROSSorCPF As Double) As Double
        New_Compute_Fund = 0
        If RowCount(Ds22PayRevision) <= 0 Then Exit Function
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim LSfundcode As String = Trim$(GetDsValue(Ds22PayRevision, "FundCode"))
        Dim LNfundAmount As Double = 0
        If LSfundcode <> "" Then
            Dim LNbase As Double = OWAW_GROSSorCPF
            LNfundAmount = m22Fund_Amount(LSfundcode, LNbase)
            If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, "FUND", LSfundcode, m22Fund_Description(LSfundcode, LNbase), 1, -LNfundAmount, -LNfundAmount, 0, "", "", "")
        End If
        New_Compute_Fund = (-1) * LNfundAmount
    End Function
    'finish
    Function New_Compute_SDL(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByVal Ds22PayRevision As DataSet, ByVal OWAW_GROSSorCPF As Double) As Boolean
        New_Compute_SDL = False
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        If vNeedInsert Then Call m22PayrollCycleDet_InsertSDL(vStaffID, vPeriod, vCycle, OWAW_GROSSorCPF)
        New_Compute_SDL = True
    End Function
    'finish
    Public Sub Compute_m22Payroll_CPF(ByVal vCompute() As String, ByVal Ds22PayRevision As DataSet, ByRef vComputeAmount() As Double)
        '  , ByRef vCPFbase_YesLimit As Double, ByRef vCPFbase_NoLimit As Double, _
        'ByRef vUpperLimit As Double, Optional ByVal vBasicPay As Double = 0, Optional ByVal vStatus As String = ""


        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        vComputeAmount(0) = 0 'LNcpfEmployee
        vComputeAmount(1) = 0 'LNcpfEmployer
        vComputeAmount(2) = 0 'LNcpfBase
        vComputeAmount(3) = 0 'LNoriCpfBase
        vComputeAmount(4) = 0 'LNcpfLimit
        Dim OW As Double = vComputeAmount(5) 'OrdinaryWages
        Dim AW As Double = vComputeAmount(6) 'AdditionalWages

        Dim LNcpfEmployee As Double = 0
        Dim LNcpfEmployer As Double = 0
        Dim LNcpfBase As Double = OW + AW
        Dim LNoriCpfBase As Double = 0
        Dim LNcpfLimit As Double = 0
        Dim vUpperLimit As Double = 0

        If RowCount(Ds22PayRevision) <= 0 Then Exit Sub
        If GetDsValue(Ds22PayRevision, "CPFYN") <> "Y" Then Exit Sub
        If GetDsValue(Ds22PayRevision, "CPFGroup") = "" Then ProcessErrorCode(vStaffID, vPeriod, vCycle, "CPF") : Exit Sub

        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT Code FROM M22CPFHEADER  WHERE CalPeriodFrom<='" & vPeriod & "' and CalPeriodTo>='" & vPeriod & "' ")
        If RowCount(vRsTemp) <= 0 Then ProcessErrorCode(vStaffID, vPeriod, vCycle, "CPF") : Exit Sub

        Dim Ages As Integer = 0
        Dim DsStaff As New DataSet
        DsStaff = cls00Connection.getDataSet("Select dateofbirth from m03staff where staffid='" & cls00Regional.String_Filter(vStaffID) & "' ")
        If IsDate(GetDsValue(DsStaff, "dateofbirth")) Then
            Ages = cls00Regional.Number_AgeExact(CDate(GetDsValue(DsStaff, "dateofbirth")), Now.Date)
        End If
        DsStaff.Clear() : DsStaff.Dispose()

        If Ages <= 0 Then
            If GetDsValue(Ds22PayRevision, "CPFsub") = "" Then ProcessErrorCode(vStaffID, vPeriod, vCycle, "CPF") : Exit Sub
            vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22CPF  WHERE REFSQLCODE=" & GetDsValue(vRsTemp, "Code") & " and CPFsub = '" & cls00Regional.String_Filter(GetDsValue(Ds22PayRevision, "CPFsub")) & "'  and CPFgroup='" & cls00Regional.String_Filter(GetDsValue(Ds22PayRevision, "CPFGroup")) & "' ")
        Else
            vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22CPF  WHERE REFSQLCODE=" & GetDsValue(vRsTemp, "Code") & " and startage< " & Ages & " and " & Ages & "<= endage and CPFgroup='" & cls00Regional.String_Filter(GetDsValue(Ds22PayRevision, "CPFGroup")) & "' ")
        End If
        If RowCount(vRsTemp) <= 0 Then ProcessErrorCode(vStaffID, vPeriod, vCycle, "CPF") : Exit Sub


        Dim Contribution As Double = 0

        vUpperLimit = Val(GetDsValue(vRsTemp, "UpperLimit"))
        Dim LNannualLimit As Double = vUpperLimit * 17
        Dim DSPREVIOUS_CPF_SUM As New DataSet, PREVIOUS_CPF_SUM As Double = 0, vBalance As Double = 0
        Dim LNperiod As String = Left(vPeriod, 4)
        DSPREVIOUS_CPF_SUM = cls00Connection.getDataSet("SELECT SUM(ISNULL(OriCpfBase,0)) As nCpf FROM m22PayrollCycle WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period LIKE '" & LNperiod & "%' AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' AND Period <= '" & cls00Regional.String_Filter(vPeriod) & "' ")
        PREVIOUS_CPF_SUM = Val(GetDsValue(DSPREVIOUS_CPF_SUM, "nCpf"))
        If PREVIOUS_CPF_SUM >= LNannualLimit Then
            GoTo CalOver
        Else
            vBalance = LNannualLimit - PREVIOUS_CPF_SUM
        End If
        DSPREVIOUS_CPF_SUM.Clear() : DSPREVIOUS_CPF_SUM.Dispose()

        If LNcpfBase <= Val(GetDsValue(vRsTemp, "Wage1Less")) Then
            LNcpfEmployer = 0
            LNcpfEmployee = 0
            'Exit Sub
        ElseIf LNcpfBase > Val(GetDsValue(vRsTemp, "Wage2Greater")) And LNcpfBase <= Val(GetDsValue(vRsTemp, "Wage2Less")) Then

            If Val(GetDsValue(vRsTemp, "StartAge")) < 35 Then
                Contribution = LNcpfBase * (Val(GetDsValue(vRsTemp, "Emp2")) / 100)
            Else
                Contribution = (LNcpfBase - Val(GetDsValue(vRsTemp, "Emp2a2"))) * Val(GetDsValue(vRsTemp, "Emp2"))
            End If
            Contribution = Math.Round(Contribution, 0)

            LNcpfEmployee = 0

            LNcpfEmployer = Contribution - LNcpfEmployee


        ElseIf LNcpfBase > Val(GetDsValue(vRsTemp, "Wage3Greater")) And LNcpfBase <= Val(GetDsValue(vRsTemp, "Wage3Less")) Then

            If Val(GetDsValue(vRsTemp, "StartAge")) < 35 Then
                Contribution = LNcpfBase * (Val(GetDsValue(vRsTemp, "Emp3a")) / 100)
                Contribution = Contribution + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Emp3b2"))) * Val(GetDsValue(vRsTemp, "Emp3b1")))
            Else
                Contribution = (LNcpfBase - Val(GetDsValue(vRsTemp, "Emp3a2"))) * Val(GetDsValue(vRsTemp, "Emp3a"))
                Contribution = Contribution + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Emp3b2"))) * Val(GetDsValue(vRsTemp, "Emp3b1")))
            End If
            Contribution = Math.Round(Contribution, 0)

            LNcpfEmployee = (LNcpfBase - Val(GetDsValue(vRsTemp, "Amt3b2"))) * Val(GetDsValue(vRsTemp, "Amt3b1"))
            LNcpfEmployee = Int(LNcpfEmployee)

            LNcpfEmployer = Contribution - LNcpfEmployee



        ElseIf LNcpfBase > Val(GetDsValue(vRsTemp, "Wage4Greater")) And LNcpfBase <= Val(GetDsValue(vRsTemp, "Wage4Less")) Then
            If Val(GetDsValue(vRsTemp, "StartAge")) < 35 Then
                Contribution = LNcpfBase * (Val(GetDsValue(vRsTemp, "Emp4a1")) / 100)
                Contribution = Contribution + Val(GetDsValue(vRsTemp, "Emp4b"))
                Contribution = Contribution + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Emp4b3"))) * Val(GetDsValue(vRsTemp, "Emp4b2")))
            Else
                Contribution = Val(GetDsValue(vRsTemp, "Emp4a1")) + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Emp4a3"))) * Val(GetDsValue(vRsTemp, "Emp4a2")))
                Contribution = Contribution + Val(GetDsValue(vRsTemp, "Emp4b"))
                Contribution = Contribution + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Emp4b3"))) * Val(GetDsValue(vRsTemp, "Emp4b2")))
            End If
            Contribution = Math.Round(Contribution, 0)

            LNcpfEmployee = Val(GetDsValue(vRsTemp, "Amt4b"))
            LNcpfEmployee = LNcpfEmployee + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Amt4b3"))) * Val(GetDsValue(vRsTemp, "Amt4b2")))
            LNcpfEmployee = Int(LNcpfEmployee)

            LNcpfEmployer = Contribution - LNcpfEmployee

        ElseIf LNcpfBase > Val(GetDsValue(vRsTemp, "Wage5Greater")) And LNcpfBase <= Val(GetDsValue(vRsTemp, "Wage5Less")) Then
            If Val(GetDsValue(vRsTemp, "StartAge")) < 35 Then
                Contribution = LNcpfBase * (Val(GetDsValue(vRsTemp, "Emp5a1")) / 100)
                Contribution = Contribution + Val(GetDsValue(vRsTemp, "Emp5b1"))
                Contribution = Contribution + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Emp5b3"))) * Val(GetDsValue(vRsTemp, "Emp5b2")))
            Else
                Contribution = Val(GetDsValue(vRsTemp, "Emp5a1"))
                Contribution = Contribution + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Emp5a3"))) * Val(GetDsValue(vRsTemp, "Emp5a2")))
                Contribution = Contribution + Val(GetDsValue(vRsTemp, "Emp5b1"))
                Contribution = Contribution + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Emp5b3"))) * Val(GetDsValue(vRsTemp, "Emp5b2")))
            End If
            Contribution = Math.Round(Contribution, 0)

            LNcpfEmployee = Val(GetDsValue(vRsTemp, "Amt5b1"))
            LNcpfEmployee = LNcpfEmployee + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Amt5b3"))) * Val(GetDsValue(vRsTemp, "Amt5b2")))
            LNcpfEmployee = Int(LNcpfEmployee)

            LNcpfEmployer = Contribution - LNcpfEmployee

        ElseIf LNcpfBase > Val(GetDsValue(vRsTemp, "Wage6Greater")) And LNcpfBase <= Val(GetDsValue(vRsTemp, "UpperLimit")) Then
            Contribution = LNcpfBase * (Val(GetDsValue(vRsTemp, "Emp6a1")) / 100)
            Contribution = Math.Round(Contribution, 0)
            LNcpfEmployee = LNcpfBase * (Val(GetDsValue(vRsTemp, "Amt6a1")) / 100)
            LNcpfEmployee = Int(LNcpfEmployee)
            LNcpfEmployer = Contribution - LNcpfEmployee
            'ElseIf (LNcpfBase > Val(GetDsValue(vRsTemp, "Wage6Greater")) And vBasicPay <= Val(GetDsValue(vRsTemp, "Wage6Greater"))) Or (vCPFBase <= Val(GetDsValue(vRsTemp, "Wage6Greater")) And vBasicPay > Val(GetDsValue(vRsTemp, "Wage6Greater")) And vStatus <> "TOT") Or (vCPFBase > Val(GetDsValue(vRsTemp, "Wage6Greater")) And vBasicPay > Val(GetDsValue(vRsTemp, "Wage6Greater"))) Then
            'vCpfEmployer = vCPFBase * Val(GetDsValue(vRsTemp, "Emp6b")) / 100
            'vCpfEmployee = vCPFBase * Val(GetDsValue(vRsTemp, "Amt6b")) / 100
        ElseIf LNcpfBase > Val(GetDsValue(vRsTemp, "UpperLimit")) Then

            If OW >= Val(GetDsValue(vRsTemp, "UpperLimit")) Then 'And AW >= Val(GetDsValue(vRsTemp, "UpperLimit"))
                Contribution = Val(GetDsValue(vRsTemp, "UpperLimit")) * (Val(GetDsValue(vRsTemp, "Emp6a1")) / 100)
                Contribution = Contribution + (AW * (Val(GetDsValue(vRsTemp, "Emp6b")) / 100))
                Contribution = Math.Round(Contribution, 0)

                LNcpfEmployee = Val(GetDsValue(vRsTemp, "UpperLimit")) * (Val(GetDsValue(vRsTemp, "Amt6a1")) / 100)
                LNcpfEmployee = LNcpfEmployee + (AW * (Val(GetDsValue(vRsTemp, "Amt6b")) / 100))
                LNcpfEmployee = Int(LNcpfEmployee)

                LNcpfEmployer = Contribution - LNcpfEmployee
            ElseIf OW < Val(GetDsValue(vRsTemp, "UpperLimit")) Then 'And AW >= Val(GetDsValue(vRsTemp, "UpperLimit"))

                Contribution = OW * (Val(GetDsValue(vRsTemp, "Emp6a1")) / 100)
                Contribution = Contribution + (AW * (Val(GetDsValue(vRsTemp, "Emp6b")) / 100))
                Contribution = Math.Round(Contribution, 0)

                LNcpfEmployee = OW * (Val(GetDsValue(vRsTemp, "Amt6a1")) / 100)
                LNcpfEmployee = LNcpfEmployee + (AW * (Val(GetDsValue(vRsTemp, "Amt6b")) / 100))
                LNcpfEmployee = Int(LNcpfEmployee)

                LNcpfEmployer = Contribution - LNcpfEmployee
            End If

        Else
            LNcpfEmployer = 0
            LNcpfEmployee = 0
            'Exit Sub
        End If

        If Contribution >= vBalance Then
            LNcpfEmployee = LNcpfEmployee * (vBalance / Contribution)
            LNcpfEmployee = Int(LNcpfEmployee)
            vBalance = Math.Round(vBalance, 0)
            LNcpfEmployer = vBalance - LNcpfEmployee
        End If



CalOver:
        vComputeAmount(0) = LNcpfEmployee
        vComputeAmount(1) = LNcpfEmployer
        vComputeAmount(2) = LNcpfBase
        vComputeAmount(3) = 0 'LNoriCpfBase
        vComputeAmount(4) = 0 'LNcpfLimit

    End Sub
#End Region

End Class

