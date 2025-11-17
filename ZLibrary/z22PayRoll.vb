Imports System.Data.SqlClient
Imports System.Globalization

Public Class z22PayRoll

    Dim vGrossPay As Decimal

#Region "REFERENCE MONITOR"
    Function AllowanceCode_Exist(ByVal vRefType As String) As Boolean
        AllowanceCode_Exist = False
        Dim vDs22AllowanceSel As New DataSet

        Try
            vDs22AllowanceSel = cls00Connection.getDataSet("SELECT * from m22Allowance " &
            "WHERE AllowanceCode = '" & cls00Regional.String_Filter(vRefType) & "'", vpConnStr)

            If vDs22AllowanceSel.Tables(0).Rows.Count <= 0 Then
                AllowanceCode_Exist = False
            Else
                AllowanceCode_Exist = True
            End If

            vDs22AllowanceSel.Clear()
            vDs22AllowanceSel.Dispose()
        Catch ex As Exception
            MsgBox("<z02Accounts.RefMon_Exist> " & ex.Message)
        End Try
    End Function

#End Region

#Region "BASE"
    'finish
    Function m22PayrollCycleDet_CPFbase(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Ds22PayRevision As DataSet, Optional ByVal CpfLimitYN As String = "") As Double
        m22PayrollCycleDet_CPFbase = 0
        Try
            Dim vRsTemp As New DataSet, vSql As String, vRsCPFupperLimit As New DataSet

            vSql = "SELECT Sum(CPFbase) as sCPFbase, SUM(Amount) AS TtlAmt FROM m22PayrollCycleDet WHERE " &
                    "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
                    "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " &
                    "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' AND " &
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
                    If Ds22PayRevision.Tables(0).Rows.Count <= 0 Then Exit Function

                    Dim LScpfSub As String
                    LScpfSub = cls00Regional.Nothing_toString(Ds22PayRevision.Tables(0).Rows(0)!CPFsub)
                    If LScpfSub = "" Then Exit Function

                    vSql = "SELECT * FROM m22CPF A,M22CPFHEADER B WHERE A.REFSQLCODE=B.CODE and A.CPFsub = '" &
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
        vRsTemp = cls00Connection.getDataSet("SELECT GenerateMethod FROM m22PayrollCycle WHERE " &
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " &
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
        vRsTemp = cls00Connection.getDataSet("SELECT AdvancePayYN FROM m22PayrollCycle WHERE " &
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " &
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
        vSql = "SELECT Period FROM m22Computation WHERE DateFrom <= CONVERT(DateTime,'" & pDate & "',103) " &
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
#End Region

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

            Dim Ds22PayRevision As New DataSet
            Ds22PayRevision = cls00Connection.getDataSet("select top 1 * from m22PayRevision where EffectPeriod<='" & cls00Regional.String_Filter(vPeriod) & "' and staffid='" & cls00Regional.String_Filter(vStaffID) & "' order by EffectPeriod desc, EffectDate DESC, EntryDate DESC")
            If RowCount(Ds22PayRevision) <= 0 Then
                'SAVE EC= NO PAY REVISION
                MsgBox("No Pay Revision")
                Exit Function
            End If

            Call Compute_BasicPay(vStaffID, vPeriod, vCycle, DateFrom, DateTo, Ds22PayRevision)

            Call Compute_Allowance(vStaffID, vPeriod, vCycle, DateFrom, DateTo, Ds22PayRevision, 0)

            If GetDsValue(Ds22PayRevision, "SDLYN") = "Y" And vCycle = "PAY" Then Call Compute_SDL(vStaffID, vPeriod, vCycle, Ds22PayRevision)

            If vCycle = "PAY" Then Call Compute_Fund(vStaffID, vPeriod, vCycle, Ds22PayRevision)

            Call m22PayrollCycle_Update(vStaffID, vPeriod, vCycle, Ds22PayRevision, DateFrom, DateTo)

            Call m22PayrollCycle_AnnualLimit(vStaffID, vPeriod, vCycle, Ds22PayRevision, DateFrom, DateTo)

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
        SqlStr = "update m22PayrollCycle set BasicPay=0,SDL=0,FWL=0,FUND=0,ALLOWANCE=0,DEDUCTION=0,NS=0,ADHOC=0,CPFEMPLOYEE=0,CPFEMPLOYER=0,CPFBASE=0,OrdinaryWages=0,AdditionalWages=0,NETTPAY=0,NORMALHOURS=0,OT1_5HOURS=0,OT2HOURS=0,OTREF=0,BONUSREF=0,DIRECTORREF=0,ORICPFBASE=0,CPFLIMIT=0,MEAL=0,TRANSPORT=0,SHIFT=0,SDLBASE=0,REIMBURSEMENTREF=0,TRANSPORTREF=0,ENTERTAINMENTREF=0,OTHERSREF=0,NSREF=0,ADDITIONREF=0,COMMISSIONREF=0,NORMALAMT=0,OT1_5AMT=0,OT2AMT=0,BONUS=0,ALLOWANCE_CPF=0,NOTIR8AREF=0,CHEQUE='',LATEDEDUCT=0,PAYVNO='',PAYVAMT=0,ADDWAGE=0,WorkDays=0 WHERE STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'"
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
                LDstartDate = CDate(GetDsValue(DsStaff, "DateJoin"))
            End If
            If IsDate(GetDsValue(DsStaff, "DateLeft")) Then
                LDendDate = CDate(GetDsValue(DsStaff, "DateLeft"))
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
            Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle,
                            Now, "BASIC", "BASIC", "BASIC SALARY", 1, LNbasic, LNbasic,
                            LNtrueCPFbase, "", "", "", LNcpfEmployee, Val(Strings.Left(vPeriod, 4)) + 1)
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
                Dim LNcpfBase As Double = 0, LNcpfEmployee As Double = 0, LNcpfEmployer As Double = 0,
                            LNtrueCPFbase As Double = 0, LNcpfLimit As Double = 0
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

                Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle,
                       Now, "ALLOWANCE", GetDsValue(DS22EmpAllowance, "AllowanceCode", i), GetDsValue(DS22EmpAllowance, "Description", i), 1,
                       Val(GetDsValue(DS22EmpAllowance, "Amount", i)), Val(GetDsValue(DS22EmpAllowance, "Amount", i)),
                       LNtrueCPFbase, GetDsValue(DS22EmpAllowance, "reftype", i), GetDsValue(DS22EmpAllowance, "ledgercode", i), GetDsValue(DS22EmpAllowance, "subledgercode", i), GetDsValue(DS22EmpAllowance, "note", i), IIf(GetDsValue(DS22EmpAllowance, "YearOfAssessment", i).Trim = "", Val(Strings.Left(vPeriod, 4)) + 1, GetDsValue(DS22EmpAllowance, "YearOfAssessment", i)), LNcpfEmployer)
            Next i
            DS22EmpAllowance.Clear()
            DS22EmpAllowance.Dispose()
        End If
        Compute_Allowance = True
    End Function
    'finish
    Function Compute_FWL(ByVal vCompute() As String, ByVal Ds22PayRevision As DataSet, ByVal LNqty As Double, ByVal vNeedInsert As Boolean, ByVal vJoinLeftStaff As Boolean) As Double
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
            Dim LNrate As Double

            If vJoinLeftStaff = True Then
                LNrate = m22FWL_DailyLevy(LSfwlcode, vDateFrom.ToString("yyyy-MM-dd"))
                LNfwlAmount = LNqty * LNrate
            Else
                LNfwlAmount = m22FWL_MonthlyLevy(LSfwlcode, vPeriod)
            End If

            If LNfwlAmount < m22FWL_MonthlyLevy(LSfwlcode, vPeriod) And LNqty <> Day(DateAdd(DateInterval.Day, -1, DateSerial(Year(vDateFrom), Month(vDateFrom) + 1, 1))) Then
                'Use Daily Levy when daily rate is lower and worker not working whole month
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "FWL", LSfwlcode, m22FWL_Description(LSfwlcode), LNqty, LNrate, LNfwlAmount, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
            Else                                                    'Use Monthly Levy
                LNfwlAmount = m22FWL_MonthlyLevy(LSfwlcode, vPeriod)
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "FWL", LSfwlcode, m22FWL_Description(LSfwlcode), 1, LNfwlAmount, LNfwlAmount, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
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

            If LNsdl < LNminAmount And LNsdl <> 0 Then
                LNsdl = LNminAmount
            End If

            Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, "SDL", "SDL", "Skill Development Levy", 1, LNsdl, LNsdl, 0, "", "", "", , Val(Strings.Left(vPeriod, 4)) + 1, , , LNtotal)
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
            LNfundAmount = m22Fund_Amount(LSfundcode, LNbase, vPeriod)

            Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle,
            Now, "FUND", LSfundcode, m22Fund_Description(LSfundcode, LNbase, vPeriod), 1,
            -LNfundAmount, -LNfundAmount, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
        End If

        Compute_Fund = True
    End Function
    'finish
    Function m22PayrollCycleDet_Gross(ByVal vStaffID As String, ByVal vPeriod As String) As Double
        Dim vRsTemp As New DataSet

        Dim LNtotal As Double
        LNtotal = 0

        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22PayrollCycleDet WHERE " &
            "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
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
    Function m22Fund_Amount(ByVal vFundcode As String, ByVal pWage As Double, ByVal vPeriod As String) As Double
        Dim vRsTemp As New DataSet
        If pWage = 0 Then
            vRsTemp = cls00Connection.getDataSet("select * from m22FundHeader A inner join m22Fund B on A.Code=B.RefSqlCode where A.CalPeriodFrom<='" & vPeriod & "' and A.CalPeriodTo>='" & vPeriod & "' and B.Fundcode = '" & cls00Regional.String_Filter(vFundcode) & "' ")
        Else
            vRsTemp = cls00Connection.getDataSet("select * from m22FundHeader A inner join m22Fund B on A.Code=B.RefSqlCode where A.CalPeriodFrom<='" & vPeriod & "' and A.CalPeriodTo>='" & vPeriod & "' and B.Fundcode = '" & cls00Regional.String_Filter(vFundcode) & "' AND StartWage <= " & pWage & " AND EndWage >= " & pWage)
        End If
        If RowCount(vRsTemp) <= 0 Then
            m22Fund_Amount = 0
        Else
            m22Fund_Amount = Val(GetDsValue(vRsTemp, "Amount"))
        End If
        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finish
    Function m22Fund_Description(ByVal vFundcode As String, ByVal vAmount As Double, ByVal vPeriod As String) As String
        Dim vRsTemp As New DataSet
        If vAmount <> 0 Then
            vRsTemp = cls00Connection.getDataSet("select B.* from m22FundHeader A inner join m22Fund B on A.Code=B.RefSqlCode where A.CalPeriodFrom<='" & vPeriod & "' and A.CalPeriodTo>='" & vPeriod & "' and B.Fundcode = '" & cls00Regional.String_Filter(vFundcode) & "' AND StartWage <= " & vAmount & " AND EndWage >= " & vAmount)
        Else
            vRsTemp = cls00Connection.getDataSet("select B.* from m22FundHeader A inner join m22Fund B on A.Code=B.RefSqlCode where A.CalPeriodFrom<='" & vPeriod & "' and A.CalPeriodTo>='" & vPeriod & "' and B.Fundcode = '" & cls00Regional.String_Filter(vFundcode) & "' AND StartWage <= " & vAmount & " AND EndWage >= " & vAmount)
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
        ds = cls00Connection.getDataSet("SELECT CpfLimitYN FROM m22PayrollType WHERE " &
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
    Public Sub m22Payroll_CPF(ByVal vStaffID As String, ByRef vCPFbase_YesLimit As Double, ByRef vCPFbase_NoLimit As Double,
    ByRef vCpfEmployee As Double, ByRef vCpfEmployer As Double, ByRef vUpperLimit As Double, ByVal vCpfSub As String, ByVal vPeriod As String, ByVal vDateFrom As Date, ByVal vDateTo As Date,
    Optional ByVal vBasicPay As Double = 0, Optional ByVal vStatus As String = "")
        Dim vRsTemp As New DataSet
        Dim vCPFBase As Double
        If vCpfSub = "" Then Exit Sub

        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22CPF A,M22CPFHEADER B WHERE A.REFSQLCODE=B.CODE and A.CPFsub = '" &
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
    Private Sub m22PayrollCycleDet_Insert(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal vEntryDate As String,
    ByVal vTYPE As String, ByVal vRefCode As String, ByVal vDescription As String, ByVal vQty As Double, ByVal vRate As Double,
    ByVal vAmount As Double, ByVal vCPFBase As Double, ByVal vRefMon As String, ByVal vLedgerCode As String, ByVal vSubLedger As String,
    Optional ByVal vNotes As String = "", Optional ByVal vYearOfAssessment As String = "", Optional ByVal vCpfEmployee As Double = 0, Optional ByVal vCpfEmployer As Double = 0,
    Optional ByVal vSDLbase As Double = 0, Optional ByVal vBasicDetCode As Double = 0)

        If IsDate(vEntryDate) Then
            vEntryDate = " CONVERT(DateTime,'" & vEntryDate & "',103) "
        End If

        cls00Connection.UpdateData("INSERT INTO m22PayrollCycleDet (StaffID,Period,Cycle,EntryDate,Type,RefCode,Description,Qty,Rate, Amount,CPFbase,Notes, YearOfAssessment ,CPFemployee,CPFemployer,SDLbase,BasicDetCode,GenerateMethod,RefMon,LedgerCode,SubLedger) VALUES ( " &
            "'" & cls00Regional.String_Filter(vStaffID) & "', " & "'" & cls00Regional.String_Filter(vPeriod) & "', " & "'" & cls00Regional.String_Filter(vCycle) & "', " & vEntryDate & "," & "'" & cls00Regional.String_Filter(vTYPE) & "', " &
            "'" & cls00Regional.String_Filter(vRefCode) & "', " & "'" & cls00Regional.String_Filter(vDescription) & "', " & vQty & "," & vRate & "," & vAmount & "," & vCPFBase & "," & "'" & cls00Regional.String_Filter(vNotes) & "', '" & cls00Regional.String_Filter(vYearOfAssessment) & "', " &
            vCpfEmployee & "," & vCpfEmployer & "," & vSDLbase & "," & vBasicDetCode & "," & "'AUTO','" & cls00Regional.String_Filter(vRefMon) & "','" & cls00Regional.String_Filter(vLedgerCode) & "','" & cls00Regional.String_Filter(vSubLedger) & "')", vpRecordsAffected)
        If vpRecordsAffected <> 1 Then
            MsgBox("Insert m22PayrollCycleDet error !")
        End If
    End Sub
    'finish
    Private Sub m22PayrollCycleDet_InsertBasic(ByVal vStaffID As String, ByVal vPeriod As String,
        ByVal vCycle As String, ByVal vDateFrom As Date, ByVal vDateTo As Date, ByVal vCpfSub As String, Optional ByVal vBasic As Double = 0)

        Dim vRs22BasicDet As New DataSet
        vRs22BasicDet = cls00Connection.getDataSet("SELECT A.*,B.Reasons FROM m22BasicDet A, m17Leave B " &
            "WHERE A.Reference=B.ApplicationID AND B.Status='A' AND " &
            "A.StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
            "A.Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " &
            "A.Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")

        With vRs22BasicDet
            For i = 0 To RowCount(vRs22BasicDet) - 1
                Dim LNcpfBase As Double, LNcpfEmployee As Double, LNcpfEmployer As Double,
                                LNcpfLimit As Double
                LNcpfBase = Val(GetDsValue(vRs22BasicDet, "Total", i))

                'This is only a rough checking for CPF Limit,
                'The final checking happens when calculating the Staff's nett pay

                If m22PayrollType_CpfLimitYN("BASIC") = "N" Then
                    Call m22Payroll_CPF(vStaffID, 0, LNcpfBase, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, vCpfSub, vPeriod, vDateFrom, vDateTo, vBasic)
                Else
                    Call m22Payroll_CPF(vStaffID, LNcpfBase, 0, LNcpfEmployee, LNcpfEmployer, LNcpfLimit, vCpfSub, vPeriod, vDateFrom, vDateTo, vBasic)
                End If

                Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle,
                Now, "BASIC", Left(GetDsValue(vRs22BasicDet, "Reference", i), 20), Left(GetDsValue(vRs22BasicDet, "Reasons", i), 50), 1,
                Val(GetDsValue(vRs22BasicDet, "Total", i)), Val(GetDsValue(vRs22BasicDet, "Total", i)),
                LNcpfBase, "", "", "", "", Val(Strings.Left(vPeriod, 4)) + 1, LNcpfEmployer, , Val(GetDsValue(vRs22BasicDet, "code", i)))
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
        vRsTemp = cls00Connection.getDataSet("SELECT SUM(OriCpfBase) As nCpf FROM m22PayrollCycle " &
            "WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
            "Period LIKE '" & LNperiod & "%' AND " &
            "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' AND " &
            "Period <= '" & cls00Regional.String_Filter(vPeriod) & "' ")

        If RowCount(vRsTemp) > 0 Then
            LNcpf = Val(GetDsValue(vRsTemp, "nCpf"))
        End If
        vRsTemp.Clear()
        'Retreive second SUM of OriCpfBase which < period
        vRsTemp = cls00Connection.getDataSet("SELECT SUM(OriCpfBase) As nCpf2 FROM m22PayrollCycle " &
            "WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
            "Period LIKE '" & LNperiod & "%' AND " &
            "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' AND " &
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
    Sub m22PayrollCycleDet_UpdateCPF(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String,
                    ByVal vTYPE As String, ByVal vCPFBase As Double, ByVal vCpfEmployee As Double, ByVal vCpfEmployer As Double)
        cls00Connection.UpdateData("UPDATE m22PayrollCycleDet SET CPFbase = '" & vCPFBase & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' AND Type = '" & vTYPE & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycleDet SET CPFemployee = '" & vCpfEmployee & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' AND Type = '" & vTYPE & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycleDet SET CPFemployer = '" & vCpfEmployer & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' AND Type = '" & vTYPE & "' ")
    End Sub    '--/
    'finish
    Function m22PayrollCycle_CPFBase(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim vRsTemp As New DataSet

        vRsTemp = cls00Connection.getDataSet("SELECT CPFBase FROM m22PayrollCycle WHERE " &
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " &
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

        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22CPF A,M22CPFHEADER B WHERE A.REFSQLCODE=B.CODE and A.CPFsub = '" &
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
    Sub m22PayrollCycle_UpdateCPF(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String,
                    ByVal vCPFBase As Double, ByVal vCpfEmployee As Double, ByVal vCpfEmployer As Double, ByVal Ds22PayRevision As DataSet, ByVal vDateFrom As Date, ByVal vDateTo As Date)
        Dim LNbasicPay As Double, LNfund As Double, LNallowance As Double
        Dim LNdeduction As Double, LNns As Double, LNBonus As Double, LNadhoc As Double
        Dim LNcpfBase_YesLimit As Double, LNcpfBase_NoLimit As Double, LNoriCpfBase As Double
        Dim LNcpfBase As Double, LNnettPay As Double
        Dim LNcpfEmployee As Double, LNcpfEmployer As Double, LNcpfLimit As Double
        Dim LNmeal As Double, LNtransport As Double, LNshift As Double

        Dim LNREIMBURSE As Decimal, LNGDEDUCT As Decimal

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

        LNREIMBURSE = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, , "REIMBURSE")
        LNGDEDUCT = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, , "G-DEDUCT")

        LNnettPay = LNbasicPay _
                    + IIf(m03Staff_FundByEmployer(vStaffID), 0, LNfund) _
                    + LNallowance + LNdeduction + LNns + LNBonus + LNadhoc _
                    + LNmeal + LNtransport + LNshift +
                    -LNcpfEmployee + LNREIMBURSE + LNGDEDUCT

        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET CPFbase = '" & LNcpfBase & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET CPFemployee = '" & LNcpfEmployee & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET CPFemployer = '" & LNcpfEmployer & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET NettPay = '" & LNnettPay & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
        cls00Connection.UpdateData("UPDATE m22PayrollCycle SET OriCpfBase = '" & LNoriCpfBase & "' WHERE StaffID = '" & vStaffID & "' AND Period = '" & vPeriod & "' AND Cycle = '" & vCycle & "' ")
    End Sub
    'finish
    Function m22PayrollCycleDet_SUMNettPay(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim vRsTemp As New DataSet, vSql As String
        vSql = "SELECT Sum(isnull(Amount,0)) as SAmount FROM m22PayrollCycleDet WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period LIKE '" & cls00Regional.String_Filter(vPeriod) & "%' AND Cycle LIKE '" & cls00Regional.String_Filter(vCycle) & "%' "
        vSql = vSql & " AND (Type <> 'FWL' AND TYPE <> 'SDL')"

        vRsTemp = cls00Connection.getDataSet(vSql)

        If RowCount(vRsTemp) <= 0 Then
            m22PayrollCycleDet_SUMNettPay = 0
        Else
            m22PayrollCycleDet_SUMNettPay = Val(GetDsValue(vRsTemp, "sAmount"))
        End If

        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function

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
    Function m22PayrollCycleDet_CPFbaseForCpfBase(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Ds22PayRevision As DataSet,
                            Optional ByVal CpfLimitYN As String = "") As Double
        m22PayrollCycleDet_CPFbaseForCpfBase = 0
        Dim vRsTemp As New DataSet, vSql As String, vRsCPFupperLimit As New DataSet

        vSql = "SELECT Sum(CPFbase) as sCPFbase, SUM(Amount) AS TtlAmt FROM m22PayrollCycleDet WHERE " &
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
                "Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND " &
                "Cycle = '" & cls00Regional.String_Filter(vCycle) & "' AND " &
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

            vRsCPFupperLimit = cls00Connection.getDataSet("SELECT * FROM m22CPF A,M22CPFHEADER B WHERE A.REFSQLCODE=B.CODE and A.CPFsub = '" &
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
        cls00Connection.UpdateData("UPDATE m22PayrollCycleDet SET SdlBase = 0 WHERE SdlBase IS NULL AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")
        Dim vRsTemp As New DataSet, vSql As String
        vSql = "SELECT Sum(isnull(SDLbase,0)) as SAmount FROM m22PayrollCycleDet WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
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
        vSql = "SELECT Sum(isnull(Amount,0)) as SAmount FROM m22PayrollCycleDet WHERE " &
                "StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND " &
                "Period LIKE '" & cls00Regional.String_Filter(vPeriod) & "%' AND " &
                "Cycle LIKE '" & cls00Regional.String_Filter(vCycle) & "%' AND " &
                "Type = 'ALLOWANCE' "
        vSql = vSql & " AND RefCode IN (SELECT AllowanceCode FROM m22EmpAllowance WHERE chkIR8A = 0 AND " &
                "(BONUS = 1 OR DIRECTOR = 1 OR TRANSPORT = 1 OR ENTERTAINMENT = 1 OR  OTHERS = 1 OR " &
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
        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22PayrollCycle WHERE StaffId = '" & cls00Regional.String_Filter(vStaffID) & "' " &
            "AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' " &
            "AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' " &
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
    Private Sub m22PayrollCycle_Update(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String, ByVal Ds22PayRevision As DataSet, ByVal vDateFrom As Date, ByVal vDateTo As Date,
    Optional ByVal vNormalHours As Double = 0, Optional ByVal vOT1_5Hours As Double = 0, Optional ByVal OT2Hours As Double = 0,
    Optional ByVal vNormalAmt As Double = 0, Optional ByVal vOT1_5Amt As Double = 0, Optional ByVal _
    OT2Amt As Double = 0, Optional ByVal pLateDeductAmt As Double = 0)

        Dim LNbasicPay As Double, LNsdl As Double, LNsdlBase As Double, LNfwl As Double, LNfund As Double,
            LNallowance As Double, LNallowance_cpf As Double, LNdeduction As Double, LNns As Double, LNBonus As Double, LNadhoc As Double,
            LNcpfEmployee As Double, LNcpfEmployer As Double, LNcpfBase As Double,
            LNcpfBase_YesLimit As Double, LNcpfBase_NoLimit As Double, LNnettPay As Double,
            LNbonusRef As Double, LNdirectorRef As Double, LNotRef As Double,
            LNadditionRef As Double, LNnsRef As Double, LNreimbursementRef As Double,
            LNtransportRef As Double, LNentertainmentRef As Double, LNcommissionRef As Double,
            LNothersRef As Double, LNnotIr8aRef As Double,
            LNoriCpfBase As Double, LNcpfLimit As Double,
            LNmeal As Double, LNtransport As Double, LNshift As Double

        Dim LNREIMBURSE As Decimal, LNGDEDUCT As Decimal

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


        LNREIMBURSE = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "REIMBURSE")
        LNGDEDUCT = m22PayrollCycleDet_SUM(vStaffID, vPeriod, vCycle, "G-DEDUCT")

        LNnettPay = LNbasicPay _
                    + IIf(m03Staff_FundByEmployer(vStaffID), 0, LNfund) _
                    + LNallowance + LNdeduction + LNns + LNBonus + LNadhoc _
                    + LNmeal + LNtransport + LNshift +
                    -LNcpfEmployee + LNREIMBURSE + LNGDEDUCT ' + LNsdl + LNfwl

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
        cls00Connection.UpdateData(" update m22PayrollCycle set BasicPay=" & LNbasicPay & ",SDL=" & LNsdl & ",SDLbase=" & LNsdlBase &
                                            ",FWL=" & LNfwl & ",Fund=" & LNfund & ",Allowance=" & LNallowance & ",Allowance_Cpf=" & LNallowance_cpf & "," &
                                            "Deduction=" & LNdeduction & ",NS=" & LNns & ",Bonus=" & LNBonus & ",Adhoc=" & LNadhoc &
                                            ",CPFemployee=" & LNcpfEmployee & ",CPFemployer=" & LNcpfEmployer & ",CPFbase=" & LNcpfBase &
                                            ",OriCPFbase=" & LNoriCpfBase & ",CPFLimit=" & LNcpfLimit & ",NettPay=" & LNnettPay &
                                            ",NormalHours=" & vNormalHours & ",OT1_5Hours=" & vOT1_5Hours & ",OT2Hours=" & OT2Hours &
                                            ",NormalAmt=" & vNormalAmt & ",OT1_5Amt=" & vOT1_5Amt & ",OT2Amt=" & OT2Amt & "," &
                                            "Meal=" & LNmeal & ",Transport=" & LNtransport & ",Shift=" & LNshift & ",BonusRef=" & LNbonusRef &
                                            ",DirectorRef=" & LNdirectorRef & ",OtRef=" & LNotRef & ",AdditionRef=" & LNadditionRef & ",NSref=" & LNnsRef &
                                            ",ReimbursementRef=" & LNreimbursementRef & ",TransportRef=" & LNtransportRef &
                                            ",EntertainmentRef=" & LNentertainmentRef & ",CommissionRef =" & LNcommissionRef &
                                            ",OthersRef=" & LNothersRef & ",NotIr8aRef=" & LNnotIr8aRef & ",LateDeduct=" & pLateDeductAmt & " " &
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
            vGrossPay = 0
            If m22PayrollCycle_PeriodLockYN(vStaffID, vPeriod, vCycle) = "Y" Then
                ProcessErrorCode(vStaffID, vPeriod, vCycle, "PERD")
                Exit Function
            End If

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

            Dim dsStaff As New DataSet
            dsStaff = cls00Connection.getDataSet("select * from m03Staff where StaffID=N'" & cls00Regional.String_Filter(vStaffID) & "'")
            'CHECK PERIOD
            Dim ComputeDatefrom As Date = Now, ComputeDateto As Date = Now, ComputeCode As Decimal = 0, WorkTimeGRP As String

            WorkTimeGRP = GetDsValue(dsStaff, "WorkTimeGRP")

            SqlStr = "SELECT  DateFrom,DateTo,WorkDays,Code,WorkTimeGRP FROM m22Computation WHERE PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'"
            If RowCount(dsStaff) > 0 Then
                SqlStr = SqlStr & " and WorkTimeGRP=N'" & cls00Regional.String_Filter(GetDsValue(dsStaff, "WorkTimeGRP")) & "' "
            End If
            DS = cls00Connection.getDataSet(SqlStr)
            If RowCount(DS) > 0 Then
                ComputeDatefrom = CDate(DS.Tables(0).Rows(0)!DateFrom)
                ComputeDateto = CDate(DS.Tables(0).Rows(0)!DateTo)
                ComputeCode = Val(GetDsValue(DS, "Code"))
            Else
                'SAVE EC= CAN NOT FIND COMPUTATION PERIOD AND CYCLE 
                DS.Clear()
                SqlStr = "SELECT  DateFrom,DateTo,WorkDays,Code,WorkTimeGRP FROM m22Computation WHERE PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'"
                DS = cls00Connection.getDataSet(SqlStr)
                If RowCount(DS) > 0 Then
                    ComputeDatefrom = CDate(DS.Tables(0).Rows(0)!DateFrom)
                    ComputeDateto = CDate(DS.Tables(0).Rows(0)!DateTo)
                    ComputeCode = Val(GetDsValue(DS, "Code"))
                Else
                    If Prompt Then MsgBox("Cannot Find computation period and cycle")
                    Exit Function
                End If

            End If
            DS.Clear()

            Dim OrdinaryWages As Double = 0, AdditionalWages As Double = 0, CPFOrdinaryWages As Double = 0
            Dim OrdinaryWages_Gross As Double = 0, AdditionalWages_Gross As Double = 0, CPFOrdinaryWages_Gross As Double = 0
            Dim vCompute(5) As String 'StaffID Period Cycle
            vCompute(0) = vStaffID
            vCompute(1) = vPeriod
            vCompute(2) = vCycle
            vCompute(3) = ComputeDatefrom
            vCompute(4) = ComputeDateto

            Dim vTotalCalculateSalary As Decimal = 0
            Dim LNnormalHours As Double = 0, LNot1_5Hours As Double = 0, LNot2Hours As Double = 0, LNholidayHours As Double = 0, LNholidayPayAmt As Double = 0
            Dim LNnormalAmt As Double = 0, LNot1_5Amt As Double = 0, LNot2Amt As Double = 0, LNIncentiveAmount As Decimal = 0, LNIncentiveHours As Decimal = 0
            Dim LNmeal As Double = 0, LNtransport As Double = 0, LNshift As Double = 0
            Dim LNlateDeductAmt As Double = 0
            Dim payCycle As String = vCycle

            Dim Ds22PayRevision As DataSet = cls00Connection.getDataSet("SELECT TOP 1 * FROM m22PayRevision WHERE EffectPeriod<='" & cls00Regional.String_Filter(vPeriod) & "' AND StaffId='" & cls00Regional.String_Filter(vStaffID) & "' ORDER BY EffectPeriod DESC, EffectDate DESC, EntryDate DESC")
            If RowCount(Ds22PayRevision) <= 0 Then
                ProcessErrorCode(vStaffID, vPeriod, vCycle, "NPR")
                Exit Function
            End If

            If vCycle <> "BONUS" Then
                'CHECK STAFF
                SqlStr = "SELECT DateJoin,DateLeft,daysperweek,PayBasis FROM m03staff WHERE (Dateleft IS NULL OR Dateleft >= CONVERT(DateTime,'" & ComputeDatefrom & "',103)) And DateJoin <=CONVERT(DateTime,'" & ComputeDateto & "',103) And type<>'' And type<>'NOT APPLICABLE' AND PAYBASIS LIKE '%" & vCycle & "%' AND STAFFID='" & cls00Regional.String_Filter(vStaffID) & "'"
                DS = cls00Connection.getDataSet(SqlStr)
                If RowCount(DS) <= 0 Then
                    ProcessErrorCode(vStaffID, vPeriod, vCycle, "STFF")
                    Exit Function
                End If

                'CALCULATE ACTUALLY WORK FROM / TO AND DAYS
                Dim DateJoin As Date = CDate("31/12/2099"), DateLeft As Date = CDate("01/01/1900")
                Dim ActuallyWorkFrom As Date = ComputeDatefrom
                Dim ActuallyWorkTo As Date = ComputeDateto
                Dim ActuallyWorkDays As Double = 0
                Dim LogicalWorkDays As Double = 0
                payCycle = GetDsValue(DS, "PayBasis")
                If Not DS.Tables(0).Rows(0)!DateJoin Is Nothing Or Not DS.Tables(0).Rows(0)!DateLeft Is Nothing Then
                    If IsDate(GetDsValue(DS, "DateJoin")) Then DateJoin = CDate(GetDsValue(DS, "DateJoin"))
                    If IsDate(GetDsValue(DS, "DateLeft")) Then DateLeft = CDate(GetDsValue(DS, "DateLeft"))
                End If
                If (DateJoin > ComputeDatefrom And DateJoin <= ComputeDateto) Then ActuallyWorkFrom = DateJoin
                If (DateLeft < ComputeDateto And DateLeft >= ComputeDatefrom) Then ActuallyWorkTo = DateLeft

                Dim pAlternativeSat As Boolean = False
                Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m22WorkTimeGRP WHERE WorkTimeGRP='" & cls00Regional.String_Filter(WorkTimeGRP) & "'")
                If RowCount(dsTmp) > 0 Then
                    pAlternativeSat = IIf(GetDsValue(dsTmp, "AlternativeSat") = "", False, GetDsValue(dsTmp, "AlternativeSat"))
                End If
                Select Case Val(GetDsValue(DS, "daysperweek")) 'HERE USE STAFF SETTING NOT COMPUTATION SETTING
                    Case 5.5 'NOW WE CONSIDER LIKE THIS  MONDAY TO SATURDAY NOON  5.5 DAYS
                        ActuallyWorkDays = cls00Regional.Date_CalDays4Week(ActuallyWorkFrom, ActuallyWorkTo, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E6", True, GetDsValue(dsTmp, "WorkMethod"), Val(GetDsValue(dsTmp, "MonthlyOffDays")))
                        LogicalWorkDays = cls00Regional.Date_CalDays4Week(ComputeDatefrom, ComputeDateto, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E6", True, GetDsValue(dsTmp, "WorkMethod"), Val(GetDsValue(dsTmp, "MonthlyOffDays")))
                    Case 5 'NOW WE CONSIDER LIKE THIS  MONDAY TO FRIDAY  5 DAYS
                        ActuallyWorkDays = cls00Regional.Date_CalDays4Week(ActuallyWorkFrom, ActuallyWorkTo, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E", True, GetDsValue(dsTmp, "WorkMethod"), Val(GetDsValue(dsTmp, "MonthlyOffDays")))
                        LogicalWorkDays = cls00Regional.Date_CalDays4Week(ComputeDatefrom, ComputeDateto, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E", True, GetDsValue(dsTmp, "WorkMethod"), Val(GetDsValue(dsTmp, "MonthlyOffDays")))
                    Case 6 'NOW WE CONSIDER LIKE THIS  MONDAY TO SATURDAY 6 DAYS
                        ActuallyWorkDays = cls00Regional.Date_CalDays4Week(ActuallyWorkFrom, ActuallyWorkTo, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E6F", True, GetDsValue(dsTmp, "WorkMethod"), Val(GetDsValue(dsTmp, "MonthlyOffDays")))
                        LogicalWorkDays = cls00Regional.Date_CalDays4Week(ComputeDatefrom, ComputeDateto, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E6F", True, GetDsValue(dsTmp, "WorkMethod"), Val(GetDsValue(dsTmp, "MonthlyOffDays")))
                    Case Else 'NOW WE CONSIDER LIKE THIS  MONDAY TO SATURDAY NOON  5.5 DAYS
                        ActuallyWorkDays = cls00Regional.Date_CalDays4Week(ActuallyWorkFrom, ActuallyWorkTo, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E6", True, GetDsValue(dsTmp, "WorkMethod"), Val(GetDsValue(dsTmp, "MonthlyOffDays")))
                        LogicalWorkDays = cls00Regional.Date_CalDays4Week(ComputeDatefrom, ComputeDateto, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E6", True, GetDsValue(dsTmp, "WorkMethod"), Val(GetDsValue(dsTmp, "MonthlyOffDays")))
                End Select
                cls00Connection.UpdateData("UPDATE m22PayrollCycle SET WorkDays=" & ActuallyWorkDays & " WHERE ISNULL(WorkDays,0)=0 AND STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'")
                DS.Clear()

                Dim ComputeMethod, CPFgroup, OTyn As String
                Dim DaysPerWeek, HoursPerDay, BasicPay_Temp, DailyBasic, HourlyBasic, OT1_5, OT2 As Decimal

                Dim dsLength As New DataSet
                dsLength = pGetTableFields("m22PayrollCycle", vpConnStr)
                ComputeMethod = Strings.Left(cls00Regional.String_Filter(GetDsValue(Ds22PayRevision, "ComputeMethod")), pGetFieldLength(dsLength, "ComputeMethod"))
                CPFgroup = Strings.Left(cls00Regional.String_Filter(GetDsValue(Ds22PayRevision, "CPFgroup")), pGetFieldLength(dsLength, "CPFgroup"))
                DaysPerWeek = Val(GetDsValue(Ds22PayRevision, "DaysPerWeek"))
                HoursPerDay = Val(GetDsValue(Ds22PayRevision, "HoursPerDay"))
                BasicPay_Temp = Val(GetDsValue(Ds22PayRevision, "BasicPay"))
                DailyBasic = Val(GetDsValue(Ds22PayRevision, "DailyBasic"))
                HourlyBasic = Val(GetDsValue(Ds22PayRevision, "HourlyBasic"))
                OT1_5 = Val(GetDsValue(Ds22PayRevision, "OT1_5"))
                OT2 = Val(GetDsValue(Ds22PayRevision, "OT2"))
                OTyn = Val(GetDsValue(Ds22PayRevision, "OTyn"))

                cls00Connection.UpdateData("UPDATE m22PayrollCycle SET ComputeMethod=N'" & ComputeMethod & "',OTyn=N'" & OTyn & "',WorkTimeGRP=N'" & WorkTimeGRP & "' ,CPFgroup=N'" & CPFgroup & "', DaysPerWeek=" & DaysPerWeek & ", HoursPerDay=" & HoursPerDay & ", BasicPay=" & BasicPay_Temp & ", DailyBasic=" & DailyBasic & ", HourlyBasic=" & HourlyBasic & ", OT1_5=" & OT1_5 & ", OT2=" & OT2 & "  WHERE  STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'")

                'Basic
                Dim BasicPay As Double = 0
                Call Get_Compute_BasicPay(vCompute, True, Ds22PayRevision, BasicPay)
                OrdinaryWages = OrdinaryWages + BasicPay
                OrdinaryWages_Gross = OrdinaryWages_Gross + BasicPay
                CPFOrdinaryWages = CPFOrdinaryWages + BasicPay
                CPFOrdinaryWages_Gross = CPFOrdinaryWages_Gross + BasicPay

                '2.TimeSheet Late Deduct
                LNlateDeductAmt = m22TimeSheet_LateDeduct(vStaffID, vPeriod, vCycle)
                If LNlateDeductAmt <> 0 Then
                    Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "DEDUCTION", "LATE PENALTY", "DEDUCTION AMOUNT FOR BEING LATE", 1, -LNlateDeductAmt, -LNlateDeductAmt, 0, "", "", "", "", Val(Strings.Left(vPeriod, 4)) + 1)
                    Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "DEDUCTION-CPF", "LATE PENALTY", "DEDUCTION AMOUNT FOR BEING LATE", 1, -LNlateDeductAmt, -LNlateDeductAmt, 0, "", "", "", "", Val(Strings.Left(vPeriod, 4)) + 1)
                End If
                CPFOrdinaryWages = CPFOrdinaryWages + (-LNlateDeductAmt)
                OrdinaryWages = OrdinaryWages + (-LNlateDeductAmt)
                OrdinaryWages_Gross = OrdinaryWages_Gross + (-LNlateDeductAmt)

                '3.TimeSheet, Get OT amount from time sheet
                Dim LNotAmt As Double = m22TimeSheet_OTamt(vStaffID, vPeriod, vCycle)
                If LNotAmt <> 0 Then
                    Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "OT", "OT AMOUNT", 1, LNotAmt, LNotAmt, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
                End If

                'Get NPL amount from Leave Record (No Pay Leave)
                Dim vNplDeduct As Double = 0
                If GetDsValue(Ds22PayRevision, "ComputeMethod") = "MONTHLY" Then
                    Call Deduct_NPL(vCompute, True, Ds22PayRevision, LogicalWorkDays, vNplDeduct)
                End If
                CPFOrdinaryWages = CPFOrdinaryWages + vNplDeduct
                OrdinaryWages = OrdinaryWages + vNplDeduct
                OrdinaryWages_Gross = OrdinaryWages_Gross + vNplDeduct

                '4.TimeSheet, Get Negative amount from time sheet

                '5.TimeSheet, Get Normal Hours, OT1_5Hours, OT2Hours from timesheet (EOF for time sheet)

                'TimeSheet OT Hour
                LNnormalHours = m22TimeSheet_NormalHours(vStaffID, vPeriod, vCycle)
                LNot1_5Hours = m22TimeSheet_OT1_5Hours(vStaffID, vPeriod, vCycle)
                LNot2Hours = m22TimeSheet_OT2Hours(vStaffID, vPeriod, vCycle)
                LNholidayHours = m22TimeSheet_HolidayHours(vStaffID, vPeriod, vCycle)
                'TimeSheet OT Amount
                LNnormalAmt = m22TimeSheet_NormalAmt(vStaffID, vPeriod, vCycle)
                LNot1_5Amt = m22TimeSheet_OT1_5Amt(vStaffID, vPeriod, vCycle)
                LNot2Amt = m22TimeSheet_OT2Amt(vStaffID, vPeriod, vCycle)
                LNholidayPayAmt = m22TimeSheet_HolidayPayAmt(vStaffID, vPeriod, vCycle)
                'Manual Hours, Leadtec is using this instead of timesheet
                'insert in the record as Adhoc (with CPF) and get the hours value also
                Call m22PayrollCycleDet_InsertManualHours(vCompute, True, LNnormalHours, LNot1_5Hours, LNot2Hours, LNnormalAmt, LNot1_5Amt, LNot2Amt, LNIncentiveAmount, LNIncentiveHours)
                OrdinaryWages = OrdinaryWages + LNot1_5Amt
                OrdinaryWages = OrdinaryWages + LNot2Amt
                OrdinaryWages = OrdinaryWages + LNholidayPayAmt
                OrdinaryWages_Gross = OrdinaryWages_Gross + LNot1_5Amt
                OrdinaryWages_Gross = OrdinaryWages_Gross + LNot2Amt
                OrdinaryWages_Gross = OrdinaryWages_Gross + LNholidayPayAmt
                CPFOrdinaryWages = CPFOrdinaryWages + LNot1_5Amt
                CPFOrdinaryWages = CPFOrdinaryWages + LNot2Amt
                CPFOrdinaryWages = CPFOrdinaryWages + LNholidayPayAmt
                CPFOrdinaryWages_Gross = CPFOrdinaryWages_Gross + LNot1_5Amt
                CPFOrdinaryWages_Gross = CPFOrdinaryWages_Gross + LNot2Amt
                CPFOrdinaryWages_Gross = CPFOrdinaryWages_Gross + LNholidayPayAmt

                AdditionalWages = AdditionalWages + LNIncentiveAmount
                AdditionalWages_Gross = AdditionalWages_Gross + LNIncentiveAmount
                'Meal
                LNmeal = m22TimeSheet_Meal(vStaffID, vPeriod, vCycle) + m22ManualHours_Meal(vStaffID, vPeriod, vCycle)
                If LNmeal <> 0 Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "MEAL", "MEAL", "MEAL", 1, LNmeal, LNmeal, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
                'Transport
                LNtransport = m22TimeSheet_Transport(vStaffID, vPeriod, vCycle) + m22ManualHours_Transport(vStaffID, vPeriod, vCycle)
                If LNtransport <> 0 Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "TRANSPORT", "TRANSPORT", "TRANSPORT", 1, LNtransport, LNtransport, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
                'Shift
                LNshift = m22TimeSheet_Shift(vStaffID, vPeriod, vCycle) + m22ManualHours_Shift(vStaffID, vPeriod, vCycle)
                If LNshift <> 0 Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "SHIFT", "SHIFT", "SHIFT", 1, LNshift, LNshift, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
            End If

            'Allowance
            Dim LOW As Double = 0, CPFLOW As Double = 0, LAW As Double = 0, NationService As Double = 0 'local variable OrdinaryWages ,local variable AdditionalWages
            Call Get_Compute_Allowance(vCompute, True, Ds22PayRevision, LOW, LAW, CPFLOW, NationService) 'get the amount  AllowanceCPF and Allowance
            CPFOrdinaryWages = CPFOrdinaryWages + CPFLOW
            OrdinaryWages = OrdinaryWages + LOW
            AdditionalWages = AdditionalWages + LAW
            'Allowance for OW GROSS AMT USE
            Dim LOW_Gross As Double = 0, LAW_Gross As Double = 0 'local variable OrdinaryWages ,local variable AdditionalWages
            Call Get_Compute_Allowance_4GrossAmtUse(vCompute, False, Ds22PayRevision, LOW_Gross, LAW_Gross) 'get the amount  AllowanceCPF and Allowance
            OrdinaryWages_Gross = OrdinaryWages_Gross + LOW_Gross
            CPFOrdinaryWages_Gross = CPFOrdinaryWages_Gross + LOW_Gross
            AdditionalWages_Gross = AdditionalWages_Gross + LAW_Gross

            'OW AND AW CPF CALCULATE
            Dim vComputeAmount(8) As Double

            vComputeAmount(0) = 0  'LNcpfEmployee
            vComputeAmount(1) = 0  'LNcpfEmployer
            vComputeAmount(2) = 0  'LNcpfBase        
            vComputeAmount(3) = 0 'LNoriCpfBase
            vComputeAmount(4) = 0 'LNcpfLimit
            vComputeAmount(5) = OrdinaryWages 'OW
            vComputeAmount(6) = AdditionalWages 'AW
            vComputeAmount(7) = CPFOrdinaryWages 'AW

            If payCycle = "1ST, PAY" Then
                If vCycle = "1ST" Then
                    Call Compute_m22Payroll_CPF(vCompute, Ds22PayRevision, vComputeAmount, vCompute, vTotalCalculateSalary:=vTotalCalculateSalary)
                Else
                    Dim vComputeAmountTotal() As Double = vComputeAmount
                    Call Compute_m22Payroll_CPF(vCompute, Ds22PayRevision, vComputeAmountTotal, vCompute, True, vTotalCalculateSalary:=vTotalCalculateSalary)
                    Dim dsPayCyc1st As New DataSet
                    dsPayCyc1st = cls00Connection.getDataSet("select CPFemployee,CPFemployer,CPFbase from m22PayrollCycle where STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='1ST' ")
                    Dim cpfEmployee1ST, cpfEmployer1ST, cpfBase1ST As Decimal
                    cpfEmployee1ST = 0
                    cpfEmployer1ST = 0
                    cpfBase1ST = 0
                    If RowCount(dsPayCyc1st) > 0 Then
                        cpfEmployee1ST = Val(GetDsValue(dsPayCyc1st, "CPFemployee"))
                        cpfEmployer1ST = Val(GetDsValue(dsPayCyc1st, "CPFemployer"))
                    End If
                    vComputeAmount(0) = vComputeAmountTotal(0) - cpfEmployee1ST
                    vComputeAmount(1) = vComputeAmountTotal(1) - cpfEmployer1ST
                End If
            Else
                Call Compute_m22Payroll_CPF(vCompute, Ds22PayRevision, vComputeAmount, vCompute, vTotalCalculateSalary:=vTotalCalculateSalary)
            End If

            vGrossPay = vGrossPay + LNmeal + LNtransport + LNshift + NationService

            'To detect whether should be Final Settle
            Dim FinalSettle As Boolean
            'Prepare the dates for Calculation of the Partial Payment
            Dim vDateJoin As Date = CDate("01/01/1900"), vDateLeft As Date = CDate("31/12/2099")
            dsStaff = cls00Connection.getDataSet("select DateJoin,DateLeft from m03staff where staffid='" & cls00Regional.String_Filter(vStaffID) & "'")
            If IsDate(GetDsValue(dsStaff, "DateJoin")) Then vDateJoin = CDate(GetDsValue(dsStaff, "DateJoin"))
            If IsDate(GetDsValue(dsStaff, "DateLeft")) Then vDateLeft = CDate(GetDsValue(dsStaff, "DateLeft"))
            dsStaff.Clear() : dsStaff.Dispose()

            If vCycle = "PAY" Then
                FinalSettle = True
                If vDateLeft < ComputeDatefrom Then
                    FinalSettle = False
                End If
            Else '1St PAY
                FinalSettle = False
                If vDateLeft <= ComputeDateto Then
                    FinalSettle = True
                End If
            End If

            'FWL
            If FinalSettle = True Then
                Dim FWLDays As Integer = 0, vJoinLeftStaff As Boolean = False
                DS = cls00Connection.getDataSet("SELECT  DateFrom,DateTo,WorkDays FROM m22Computation WHERE PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='" & cls00Regional.String_Filter(vCycle) & "'")
                If (vDateJoin >= CDate(GetDsValue(DS, "DateFrom")) And vDateJoin <= CDate(GetDsValue(DS, "DateTo"))) Or (vDateLeft >= CDate(GetDsValue(DS, "DateFrom")) And vDateLeft <= CDate(GetDsValue(DS, "DateTo"))) Then
                    vJoinLeftStaff = True
                    If (vDateJoin >= CDate(GetDsValue(DS, "DateFrom")) And vDateJoin <= CDate(GetDsValue(DS, "DateTo"))) Then
                        FWLDays = Val((CDate(GetDsValue(DS, "DateTo")) - vDateJoin).Days) + 1
                    ElseIf (vDateLeft >= CDate(GetDsValue(DS, "DateFrom")) And vDateLeft <= CDate(GetDsValue(DS, "DateTo"))) Then
                        FWLDays = Val((vDateLeft - CDate(GetDsValue(DS, "DateFrom"))).Days) + 1
                    End If
                End If

                '/////////////////////////////////////////////////////////////////////////////////////
                If RowCount(DS) <> 0 Then
                    If vCycle = "PAY" Then
                        FWLDays = FWLDays + 15
                    End If
                End If

                '/////////////////////////////////////////////////////////////////////////////////////

                Call Compute_FWL(vCompute, Ds22PayRevision, FWLDays, True, vJoinLeftStaff)
                DS.Clear()
                DS.Dispose()
            End If
            'FUND
            Dim vFund As Decimal = 0
            If FinalSettle = True Then
                If RowCount(Ds22PayRevision) > 0 Then
                    Dim dsPayRevisionDet As New DataSet
                    dsPayRevisionDet = cls00Connection.getDataSet(" select * from m22PayRevisionDet where SourceSQL='" & GetDsValue(Ds22PayRevision, "Code") & "'")
                    If RowCount(dsPayRevisionDet) > 0 Then
                        For i = 0 To RowCount(dsPayRevisionDet) - 1
                            vFund = vFund + New_Compute_Fund2(vCompute, True, GetDsValue(dsPayRevisionDet, "FundCode", i), IIf(vppZpayrollFundCpf = "Y", (vGrossPay), (vGrossPay)))
                        Next
                        OrdinaryWages_Gross = OrdinaryWages_Gross + vFund
                    End If
                    Dim fundCode As String = GetDsValue(Ds22PayRevision, "FundCode")
                    If fundCode.Trim <> "" Then
                        Dim dsTemp As New DataSet
                        dsTemp = cls00Connection.getDataSet("select 1 from m22Fund  where FundCode=N'" & cls00Regional.String_Filter(fundCode) & "'")
                        If RowCount(dsTemp) > 0 Then
                            OrdinaryWages_Gross = OrdinaryWages_Gross + New_Compute_Fund2(vCompute, True, fundCode, IIf(vppZpayrollFundCpf = "Y", (vGrossPay), (vGrossPay)))
                        End If
                        dsTemp.Dispose()
                    End If
                End If
            End If
            'SDL
            If GetDsValue(Ds22PayRevision, "SDLYN") = "Y" And (FinalSettle = True OrElse vCycle = "BONUS") Then

                Dim sdlBase As Decimal
                Dim dsSdl As New DataSet
                dsSdl = cls00Connection.getDataSet("select * from m22payrollcycle where staffid='" & cls00Regional.String_Filter(vStaffID) & "' and period='" & cls00Regional.String_Filter(vPeriod) & "' ")
                If RowCount(dsSdl) > 0 Then
                    sdlBase = vGrossPay
                End If

                If payCycle = "1ST, PAY" And vCycle = "PAY" Then

                    Dim dsDet, dsSdlBase, dsAllowance As New DataSet
                    dsDet = cls00Connection.getDataSet("select ISNULL (sum(Amount),0) as TotalAmt from m22PayrollCycleDet where staffID='" & cls00Regional.String_Filter(vStaffID) & "' and Period='" & cls00Regional.String_Filter(vPeriod) & "' and (Type ='BASIC' or Type ='ADHOC' or Type='G-DEDUCT')  ")

                    Dim totalAmt As Decimal = Val(GetDsValue(dsDet, "TotalAmt"))
                    dsDet = cls00Connection.getDataSet("select RefCode,Amount from m22PayrollCycleDet where staffID='" & cls00Regional.String_Filter(vStaffID) & "' and Period='" & cls00Regional.String_Filter(vPeriod) & "' and Type ='ALLOWANCE'")
                    If RowCount(dsDet) > 0 Then
                        For i = 0 To RowCount(dsDet) - 1
                            dsAllowance = cls00Connection.getDataSet("select SDL from m22EmpAllowance where staffID='" & cls00Regional.String_Filter(vStaffID) & "' and (Period='" & cls00Regional.String_Filter(vPeriod) & "' or Period='') and AllowanceCode='" & cls00Regional.String_Filter(GetDsValue(dsDet, "RefCode", i)) & "'")
                            If RowCount(dsAllowance) > 0 Then
                                If GetDsValue(dsAllowance, "SDL") <> "" Then
                                    If CBool(GetDsValue(dsAllowance, "SDL")) = True Then
                                        totalAmt = totalAmt + Val(GetDsValue(dsDet, "Amount", i))
                                    End If
                                End If
                            End If
                        Next
                    End If
                    sdlBase = totalAmt
                End If

                Call New_Compute_SDL(vCompute, True, Ds22PayRevision, sdlBase)
            End If

            'UPDATE TO m22PayrollCycle
            Call Compute_m22PayrollCycle_Update(vCompute, Ds22PayRevision, vComputeAmount, LNnormalHours, LNot1_5Hours, LNot2Hours, LNnormalAmt, LNot1_5Amt, LNot2Amt, LNlateDeductAmt,
                                                vIncentiveAmount:=LNIncentiveAmount, vIncentiveHours:=LNIncentiveHours)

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
    Sub Get_Compute_BasicPay(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByVal Ds22PayRevision As DataSet, ByRef vBasicPay As Double)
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
                LDstartDate = CDate(GetDsValue(DsStaff, "DateJoin"))
            End If
            If IsDate(GetDsValue(DsStaff, "DateLeft")) Then
                LDendDate = CDate(GetDsValue(DsStaff, "DateLeft"))
            End If
        End If

        If UCase(GetDsValue(DsStaff, "PayBasis")) Like "*" & UCase(vCycle) & "*" Then
            Dim LNbasic As Double = 0
            Dim LNbasicCycle As Double = 0

            If UCase(GetDsValue(Ds22PayRevision, "PayCompute")) = "MOM-SING" Then
                LNbasic = Val(GetDsValue(Ds22PayRevision, "BasicPay"))
                LNbasicCycle = Val(GetDsValue(Ds22PayRevision, "BasicPay")) / (Val(GetDsValue(DsStaff, "PayBasis")) + 1)
                If (LDstartDate > LDdatefrom And LDstartDate <= LDdateto) Or (LDendDate < LDdateto And LDendDate >= LDdatefrom) Then
                    Dim Ds22PayrollSumm As New DataSet
                    Ds22PayrollSumm = cls00Connection.getDataSet("select * from m22PayrollCycle where staffid='" & cls00Regional.String_Filter(vStaffID) & "' and period='" & cls00Regional.String_Filter(vPeriod) & "' and cycle='" & cls00Regional.String_Filter(vCycle) & "' ")
                    Dim WorkDaysActual As Double = Val(GetDsValue(Ds22PayrollSumm, "WorkDays"))
                    Ds22PayrollSumm.Clear() : Ds22PayrollSumm.Dispose()

                    Dim WorkDays As Double
                    Dim dsComputeMethod As DataSet
                    Dim sqlTemp As String = "SELECT TOP 1 * FROM m22PayRevision WHERE StaffId = '" & vStaffID & "' AND EffectPeriod<='" & vPeriod & "' ORDER BY EffectPeriod DESC"
                    dsComputeMethod = cls00Connection.getDataSet(sqlTemp)
                    If GetDsValue(dsComputeMethod, "ComputeMethod") = "MONTHLY" And Val(GetDsValue(dsComputeMethod, "DaysPerWeek") <> 0) Then

                        Dim Ds22PayrollPeriod As New DataSet
                        Dim SqlStr As String = "select * from m22Computation where period='" & cls00Regional.String_Filter(vPeriod) & "' and cycle='" & cls00Regional.String_Filter(vCycle) & "'"
                        SqlStr = SqlStr & " and (WorkTimeGRP=N'" & cls00Regional.String_Filter(GetDsValue(DsStaff, "WorkTimeGRP")) & "' Or IsNull(WorkTimeGRP, '')='') Order By WorkTimeGRP Desc"
                        Ds22PayrollPeriod = cls00Connection.getDataSet(SqlStr)
                        Dim ActuallyWorkFrom As Date = CDate(GetDsValue(Ds22PayrollPeriod, "DateFrom"))
                        Dim ActuallyWorkTo As Date = CDate(GetDsValue(Ds22PayrollPeriod, "DateTo"))
                        Dim ComputeCode As Decimal = Val(GetDsValue(Ds22PayrollPeriod, "Code"))
                        Dim WorkTimeGRP As String = GetDsValue(Ds22PayrollPeriod, "WorkTimeGRP")

                        Dim tmp As String = cls00Common.pGetFiledValue("m22WorkTimeGRP", "AlternativeSat", "WorkTimeGRP", WorkTimeGRP, vpConnStr)
                        Dim pAlternativeSat As Boolean = IIf(tmp = "", False, tmp)
                        Select Case Val(GetDsValue(dsComputeMethod, "daysperweek")) 'HERE USE STAFF SETTING NOT COMPUTATION SETTING
                            Case 5.5 'NOW WE CONSIDER LIKE THIS  MONDAY TO SATURDAY NOON  5.5 DAYS
                                WorkDays = cls00Regional.Date_CalDays4Week(ActuallyWorkFrom, ActuallyWorkTo, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E6", True)
                            Case 5 'NOW WE CONSIDER LIKE THIS  MONDAY TO FRIDAY  5 DAYS
                                WorkDays = cls00Regional.Date_CalDays4Week(ActuallyWorkFrom, ActuallyWorkTo, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E", True)
                            Case 6 'NOW WE CONSIDER LIKE THIS  MONDAY TO SATURDAY 6 DAYS
                                WorkDays = cls00Regional.Date_CalDays4Week(ActuallyWorkFrom, ActuallyWorkTo, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E6F", True)
                            Case Else 'NOW WE CONSIDER LIKE THIS  MONDAY TO SATURDAY NOON  5.5 DAYS
                                WorkDays = cls00Regional.Date_CalDays4Week(ActuallyWorkFrom, ActuallyWorkTo, pAlternativeSat, pGet22CompAltSat(ComputeCode), "1A2B3C4D5E6", True)
                        End Select

                    Else
                        Dim Ds22PayrollPeriod As New DataSet
                        Ds22PayrollPeriod = cls00Connection.getDataSet("select * from m22Computation where period='" & cls00Regional.String_Filter(vPeriod) & "' and cycle='" & cls00Regional.String_Filter(vCycle) & "'")
                        WorkDays = Val(GetDsValue(Ds22PayrollPeriod, "WorkDays"))
                        Ds22PayrollPeriod.Clear() : Ds22PayrollPeriod.Dispose()
                    End If
                    If WorkDays = 0 Then
                        LNbasicCycle = 0
                    Else
                        LNbasicCycle = cls00Regional.Number_Round(LNbasic * WorkDaysActual / WorkDays / (Val(GetDsValue(DsStaff, "PayBasis")) + 1), 2)
                    End If
                End If
            Else
                LNbasic = Val(GetDsValue(Ds22PayRevision, "BasicPay"))
                LNbasicCycle = Val(GetDsValue(Ds22PayRevision, "BasicPay")) / (Val(GetDsValue(DsStaff, "PayBasis")) + 1)
                If (LDstartDate > LDdatefrom And LDstartDate <= LDdateto) Or (LDendDate < LDdateto And LDendDate >= LDdatefrom) Then
                    LNbasicCycle = cls00Regional.Number_Round(LNbasic * (DateDiff(DateInterval.Day, LDstartDate, LDendDate) + 1) / (DateDiff(DateInterval.Day, LDdatefrom, LDdateto) + 1) / (Val(GetDsValue(DsStaff, "PayBasis")) + 1), 2)
                End If
            End If

            '1, Time Sheet, Consider NULL data
            Call m22TimeSheet_ReplaceNULL(vStaffID, vPeriod, vCycle)
            '2, Time Sheet, For Daily Worker, get Monthly Pay(Normal Hour) as basic
            Dim LNmonthlyPay As Double = 0
            LNmonthlyPay = LNmonthlyPay + m22TimeSheet_MonthlyPay(vStaffID, vPeriod, vCycle)
            LNmonthlyPay = LNmonthlyPay + m22ManualHours_MonthlyPay(vStaffID, vPeriod, vCycle)
            If LNmonthlyPay <> 0 And GetDsValue(Ds22PayRevision, "ComputeMethod") & "" = "DAILY" Then
                LNbasic = LNmonthlyPay
                LNbasicCycle = LNmonthlyPay
            ElseIf LNmonthlyPay <> 0 And GetDsValue(Ds22PayRevision, "ComputeMethod") & "" = "HOURLY" Then
                LNbasic = LNmonthlyPay
                LNbasicCycle = LNmonthlyPay
            End If

            If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, "BASIC", "BASIC", "BASIC SALARY", 1, LNbasicCycle, LNbasicCycle, 0, "", "", "", "", Val(Strings.Left(vPeriod, 4)) + 1)
            vBasicPay = LNbasicCycle
        End If

    End Sub
    'finish
    Private Sub m22TimeSheet_ReplaceNULL(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String)
        Dim LScon As String
        LScon = " AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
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
        Dim LSsql As String = " SELECT SUM(isnull(FNormalAmt,0)) as MonthlyPay FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_MonthlyPay = 0
        Else
            m22TimeSheet_MonthlyPay = Val(GetDsValue(vRsTemp, "MonthlyPay"))
        End If
        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22ManualHours_MonthlyPay(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String = " SELECT SUM(isnull(NormalAmount,0)) as MonthlyPay FROM m22ManualHours  WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND (Period = '" & cls00Regional.String_Filter(vPeriod) & "' or Period = '' or Period IS NULL) AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22ManualHours_MonthlyPay = 0
        Else
            m22ManualHours_MonthlyPay = Val(GetDsValue(vRsTemp, "MonthlyPay"))
        End If
        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_LateDeduct(ByVal pStaffID As String, ByVal pPeriod As String, pCycle As String) As Double
        Dim LSsql As String = "SELECT SUM(isnull(DNormalAmt,0)) AS DeductAmt FROM m22TimeSheet WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(pStaffID) & "' AND Period = '" & cls00Regional.String_Filter(pPeriod) & "' AND Cycle = '" & cls00Regional.String_Filter(pCycle) & "' "
        Dim LRsTemp As New DataSet
        LRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(LRsTemp) <= 0 Then
            m22TimeSheet_LateDeduct = 0
        Else
            m22TimeSheet_LateDeduct = Val(GetDsValue(LRsTemp, "DeductAmt"))
        End If
        LRsTemp.Clear() : LRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_OTamt(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String = "SELECT SUM(isnull(FOT1_5Amt,0)+isnull(FOT2Amt,0)+isnull(HolidayPayAmt,0)) as OTamt FROM m22TimeSheet WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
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
            If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "DEDUCTION", "NO PAY LEAVE DEDUCT AMOUNT FOR " & LNnplDays & " DAYS", 1, LNnplDeduct, LNnplDeduct, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
            If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "DEDUCTION-CPF", "NO PAY LEAVE DEDUCT AMOUNT FOR " & LNnplDays & " DAYS", 1, LNnplDeduct, LNnplDeduct, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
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
        vRsTemp.Clear() : vRsTemp.Dispose()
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
        vRsTemp.Clear() : vRsTemp.Dispose()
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
        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_NormalAmt(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String = " SELECT SUM(isnull(FNormalAmt,0)) as NormalAmt FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_NormalAmt = 0
        Else
            m22TimeSheet_NormalAmt = Val(GetDsValue(vRsTemp, "NormalAmt"))
        End If
        vRsTemp.Clear() : vRsTemp.Dispose()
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
        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_OT2Amt(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String = " SELECT SUM(isnull(FOT2Amt,0)) as OT2Amt FROM m22TimeSheet  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22TimeSheet_OT2Amt = 0
        Else
            m22TimeSheet_OT2Amt = Val(GetDsValue(vRsTemp, "OT2Amt"))
        End If
        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_HolidayHours(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String = "SELECT SUM(isnull(HolidayHours,0)) as HolidayHours FROM m22TimeSheet WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim LRsTemp As New DataSet
        LRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(LRsTemp) <= 0 Then
            m22TimeSheet_HolidayHours = 0
        Else
            m22TimeSheet_HolidayHours = Val(GetDsValue(LRsTemp, "HolidayHours"))
        End If
        LRsTemp.Clear() : LRsTemp.Dispose()
    End Function
    'finish
    Private Function m22TimeSheet_HolidayPayAmt(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String = "SELECT SUM(isnull(HolidayPayAmt,0)) as HolidayPayAmt FROM m22TimeSheet WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period = '" & cls00Regional.String_Filter(vPeriod) & "' AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim LRsTemp As New DataSet
        LRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(LRsTemp) <= 0 Then
            m22TimeSheet_HolidayPayAmt = 0
        Else
            m22TimeSheet_HolidayPayAmt = Val(GetDsValue(LRsTemp, "HolidayPayAmt"))
        End If
        LRsTemp.Clear() : LRsTemp.Dispose()
    End Function
    'finish
    Private Sub m22PayrollCycleDet_InsertManualHours(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByRef vNormalHours As Double, ByRef vOT1_5Hours As Double, ByRef vOT2Hours As Double, ByRef vNormalAmt As Double, ByRef vOT1_5Amt As Double, ByRef vOT2Amt As Double, ByRef vIncentiveAmount As Decimal, ByRef vIncentiveHours As Decimal)
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vYearOfAssessment As String = ""
        Dim vRemarks As String = ""

        Dim vRs22ManualHours As New DataSet
        vRs22ManualHours = cls00Connection.getDataSet("SELECT * FROM m22ManualHours WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND (Period = '" & cls00Regional.String_Filter(vPeriod) & "' or Period = '' or Period IS NULL) AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' ")
        For i = 0 To RowCount(vRs22ManualHours) - 1
            If Val(GetDsValue(vRs22ManualHours, "OT1_5Amount", i)) <> 0 Then
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "OT", "OT 1.5 hours amount" & "(" & Val(GetDsValue(vRs22ManualHours, "OT1_5Hours", i)) & " Hrs, @ " & Val(GetDsValue(vRs22ManualHours, "OT1_5Rate", i)) & ")", Val(GetDsValue(vRs22ManualHours, "OT1_5Hours", i)), Val(GetDsValue(vRs22ManualHours, "OT1_5Rate", i)), Val(GetDsValue(vRs22ManualHours, "OT1_5Amount", i)), 0, "", "", "", GetDsValue(vRs22ManualHours, "Remarks", i), IIf(GetDsValue(vRs22ManualHours, "YearOfAssessment", i).Trim = "", Val(Strings.Left(vPeriod, 4)) + 1, GetDsValue(vRs22ManualHours, "YearOfAssessment", i)))
            End If
            If Val(GetDsValue(vRs22ManualHours, "OT2Amount", i)) <> 0 Then
                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "ADHOC", "OT", "OT 2.0 Hours amount" & "(" & Val(GetDsValue(vRs22ManualHours, "OT2Hours", i)) & " Hrs, @ " & Val(GetDsValue(vRs22ManualHours, "OT2Rate", i)) & ")", Val(GetDsValue(vRs22ManualHours, "OT2Hours", i)), Val(GetDsValue(vRs22ManualHours, "OT2Rate", i)), Val(GetDsValue(vRs22ManualHours, "OT2Amount", i)), 0, "", "", "", GetDsValue(vRs22ManualHours, "Remarks", i), IIf(GetDsValue(vRs22ManualHours, "YearOfAssessment", i).Trim = "", Val(Strings.Left(vPeriod, 4)) + 1, GetDsValue(vRs22ManualHours, "YearOfAssessment", i)))
            End If
            vNormalHours = vNormalHours + Val(GetDsValue(vRs22ManualHours, "NormalHours", i))
            vOT1_5Hours = vOT1_5Hours + Val(GetDsValue(vRs22ManualHours, "OT1_5Hours", i))
            vOT2Hours = vOT2Hours + Val(GetDsValue(vRs22ManualHours, "OT2Hours", i))

            vNormalAmt = vNormalAmt + Val(GetDsValue(vRs22ManualHours, "NormalAmount", i))
            vOT1_5Amt = vOT1_5Amt + Val(GetDsValue(vRs22ManualHours, "OT1_5Amount", i))
            vOT2Amt = vOT2Amt + Val(GetDsValue(vRs22ManualHours, "OT2Amount", i))
            If IIf(GetDsValue(vRs22ManualHours, "Incentive", i) = "", False, GetDsValue(vRs22ManualHours, "Incentive", i)) Then
                vIncentiveAmount += Val(GetDsValue(vRs22ManualHours, "IncentiveAmount", i))
                vYearOfAssessment = GetDsValue(vRs22ManualHours, "YearOfAssessment", i)
                vRemarks = GetDsValue(vRs22ManualHours, "Remarks", i)
                vIncentiveHours += Val(GetDsValue(vRs22ManualHours, "IncentiveHours", i))
            End If
        Next

        If vIncentiveHours > 0 Then
            If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "INCENTIVE", "INCENTIVE", "Incentive Amount", vIncentiveHours, vIncentiveAmount / vIncentiveHours, vIncentiveAmount, 0, "", "", "", vRemarks, IIf(vYearOfAssessment.Trim = "", Val(Strings.Left(vPeriod, 4)) + 1, vYearOfAssessment))
        End If

        vRs22ManualHours.Clear() : vRs22ManualHours.Dispose()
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
        vRsTemp.Clear() : vRsTemp.Dispose()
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
        vRsTemp.Clear() : vRsTemp.Dispose()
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
        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finish
    Private Function m22ManualHours_Transport(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String = " SELECT SUM(isnull(Transport,0)) as Transport FROM m22ManualHours  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22ManualHours_Transport = 0
        Else
            m22ManualHours_Transport = Val(GetDsValue(vRsTemp, "Transport"))
        End If
        vRsTemp.Clear() : vRsTemp.Dispose()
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
        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finihs
    Private Function m22ManualHours_Shift(ByVal vStaffID As String, ByVal vPeriod As String, ByVal vCycle As String) As Double
        Dim LSsql As String = " SELECT SUM(Shift) as Shift FROM m22ManualHours  WHERE 1=1 AND StaffID = '" & cls00Regional.String_Filter(vStaffID) & "'  AND Period = '" & cls00Regional.String_Filter(vPeriod) & "'  AND Cycle = '" & cls00Regional.String_Filter(vCycle) & "' "
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) <= 0 Then
            m22ManualHours_Shift = 0
        Else
            m22ManualHours_Shift = Val(GetDsValue(vRsTemp, "Shift"))
        End If
        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finish
    Function m22FWL_DailyLevy(vFWLcode As String, ByVal vDate As String) As Double
        Dim vRsTemp As New DataSet
        vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22FWL A left join m22FWLHeader B on A.RefSqlCode=B.code  WHERE A.FWLcode = '" & cls00Regional.String_Filter(vFWLcode) & "' and B.DateFrom<='" & vDate & "' and B.DateTo>='" & vDate & "' ")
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

    Function m22FWL_MonthlyLevy(vFWLcode As String, vPeriod As String) As Double
        Dim vRsTemp As New DataSet, vDate As String = "", sqlStr As String

        If Len(vPeriod) = 6 Then vDate = "01/" & vPeriod.Substring(4, 2) & "/" & vPeriod.Substring(0, 4)
        sqlStr = "SELECT * FROM m22FWL A left join   m22FWLHeader B on A.RefSqlCode=B.Code WHERE A.FWLcode = '" & cls00Regional.String_Filter(vFWLcode) & "'"
        If vDate <> "" Then sqlStr = sqlStr & " and B.DateFrom<=CONVERT (datetime,'" & vDate & "',103) AND B.DateTo>=CONVERT (datetime,'" & vDate & "',103)"

        vRsTemp = cls00Connection.getDataSet(sqlStr)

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
    Sub Get_Compute_Allowance(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByVal Ds22PayRevision As DataSet, ByRef vOrdinaryWages As Double, ByRef vAdditionalWages As Double, ByRef vCPFOrdinaryWages As Double, ByRef vNationService As Double)
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        Dim DS22EmpAllowance As New DataSet
        vOrdinaryWages = 0 : vAdditionalWages = 0
        Dim Sql As String = "select * from m22EmpAllowance where  cycle='" & cls00Regional.String_Filter(vCycle) & "' and staffiD='" & cls00Regional.String_Filter(vStaffID) & "' AND ( (Period='" & cls00Regional.String_Filter(vPeriod) & "') or " &
                                               "( (Period is null or Period = '') and (PeriodStart <='" & cls00Regional.String_Filter(vPeriod) & "' ) and (PeriodEnd >='" & cls00Regional.String_Filter(vPeriod) & "' ) ) or " &
                                               "( (Period is null or Period = '') and (PeriodStart <='" & cls00Regional.String_Filter(vPeriod) & "' ) and (PeriodEnd is null or PeriodEnd = '') ) or " &
                                               "( (Period is null or Period = '') and (PeriodStart is null or PeriodStart = '') and (PeriodEnd >='" & cls00Regional.String_Filter(vPeriod) & "' ) ) or " &
                                               "( (Period is null or Period = '') and (PeriodStart is null or PeriodStart = '') and (PeriodEnd is null or PeriodEnd = '') ) " &
                                               " )"
        DS22EmpAllowance = cls00Connection.getDataSet(Sql)

        If RowCount(DS22EmpAllowance) > 0 Then
            For i = 0 To RowCount(DS22EmpAllowance) - 1
                Dim BooleanCPF As Boolean = DBNull2False(DS22EmpAllowance.Tables(0).Rows(i)!CPF)
                Dim BooleanAdditional As Boolean = DBNull2False(DS22EmpAllowance.Tables(0).Rows(i)!Additional)
                Dim LeaveAbsence As Boolean = IIf(GetDsValue(DS22EmpAllowance, "LeaveAbsence", i) <> "", GetDsValue(DS22EmpAllowance, "LeaveAbsence", i), False)
                Dim DeductOthers As Boolean = IIf(GetDsValue(DS22EmpAllowance, "DeductOthers", i) <> "", GetDsValue(DS22EmpAllowance, "DeductOthers", i), False)
                Dim Reimburse As Boolean = IIf(GetDsValue(DS22EmpAllowance, "Reimbursement", i) <> "", GetDsValue(DS22EmpAllowance, "Reimbursement", i), False)
                Dim ReimburseOther As Boolean = IIf(GetDsValue(DS22EmpAllowance, "RecomOthers", i) <> "", GetDsValue(DS22EmpAllowance, "RecomOthers", i), False)
                Dim Bonus As Boolean = IIf(GetDsValue(DS22EmpAllowance, "Bonus", i) <> "", GetDsValue(DS22EmpAllowance, "Bonus", i), False)
                Dim NationService As Boolean = IIf(GetDsValue(DS22EmpAllowance, "DeductNationService", i) <> "", GetDsValue(DS22EmpAllowance, "DeductNationService", i), False)

                If BooleanCPF = True And BooleanAdditional = True Then
                    vAdditionalWages = vAdditionalWages + Val(GetDsValue(DS22EmpAllowance, "Amount", i))
                End If

                If (BooleanCPF = True And BooleanAdditional = False) Or LeaveAbsence = True Or DeductOthers = True Then
                    vOrdinaryWages = vOrdinaryWages + Val(GetDsValue(DS22EmpAllowance, "Amount", i))
                End If

                If (BooleanCPF = True And BooleanAdditional = False) Or LeaveAbsence = True Or DeductOthers = True Then
                    vCPFOrdinaryWages = vCPFOrdinaryWages + Val(GetDsValue(DS22EmpAllowance, "Amount", i))
                End If

                If NationService Then
                    vNationService = vNationService + Val(GetDsValue(DS22EmpAllowance, "Amount", i))
                End If

                '[/CHRISTIAN] 20140506 ST201405-000068
                Dim vType As String = ""
                If Val(GetDsValue(DS22EmpAllowance, "Amount", i)) < 0 Then
                    vType = "DEDUCTION"
                Else
                    vType = "ALLOWANCE"
                End If

                If Reimburse = True Or ReimburseOther = True Then
                    vType = "REIMBURSE"
                End If

                If LeaveAbsence = True Or DeductOthers = True Then
                    vType = "G-DEDUCT"
                End If

                If Bonus = True Then
                    vType = "BONUS"
                End If

                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, vType, GetDsValue(DS22EmpAllowance, "AllowanceCode", i), GetDsValue(DS22EmpAllowance, "Description", i), 1,
                                                       Val(GetDsValue(DS22EmpAllowance, "Amount", i)), Val(GetDsValue(DS22EmpAllowance, "Amount", i)), 0, GetDsValue(DS22EmpAllowance, "reftype", i), GetDsValue(DS22EmpAllowance, "ledgercode", i),
                                                       GetDsValue(DS22EmpAllowance, "subledgercode", i), GetDsValue(DS22EmpAllowance, "note", i), IIf(GetDsValue(DS22EmpAllowance, "YearOfAssessment", i).Trim = "", Val(Strings.Left(vPeriod, 4)) + 1, GetDsValue(DS22EmpAllowance, "YearOfAssessment", i)))
                If vType = "DEDUCTION" AndAlso BooleanCPF Then
                    vType = "DEDUCTION-CPF"
                    If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, vType, GetDsValue(DS22EmpAllowance, "AllowanceCode", i), GetDsValue(DS22EmpAllowance, "Description", i), 1,
                                       Val(GetDsValue(DS22EmpAllowance, "Amount", i)), Val(GetDsValue(DS22EmpAllowance, "Amount", i)), 0, GetDsValue(DS22EmpAllowance, "reftype", i), GetDsValue(DS22EmpAllowance, "ledgercode", i),
                                       GetDsValue(DS22EmpAllowance, "subledgercode", i), GetDsValue(DS22EmpAllowance, "note", i), IIf(GetDsValue(DS22EmpAllowance, "YearOfAssessment", i).Trim = "", Val(Strings.Left(vPeriod, 4)) + 1, GetDsValue(DS22EmpAllowance, "YearOfAssessment", i)))
                End If
            Next i
        End If
        DS22EmpAllowance.Clear()
        DS22EmpAllowance.Dispose()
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
                End If
                Dim vType As String = ""
                If Val(GetDsValue(DS22EmpAllowance, "Amount", i)) < 0 Then
                    vType = "DEDUCTION"
                Else
                    vType = "ALLOWANCE"
                End If

                If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, vType, GetDsValue(DS22EmpAllowance, "AllowanceCode", i), GetDsValue(DS22EmpAllowance, "Description", i), 1,
                                                       Val(GetDsValue(DS22EmpAllowance, "Amount", i)), Val(GetDsValue(DS22EmpAllowance, "Amount", i)), 0, GetDsValue(DS22EmpAllowance, "reftype", i), GetDsValue(DS22EmpAllowance, "ledgercode", i),
                                                       GetDsValue(DS22EmpAllowance, "subledgercode", i), GetDsValue(DS22EmpAllowance, "note", i), IIf(GetDsValue(DS22EmpAllowance, "YearOfAssessment", i).Trim = "", Val(Strings.Left(vPeriod, 4)) + 1, GetDsValue(DS22EmpAllowance, "YearOfAssessment", i)))
            Next i
        End If
        DS22EmpAllowance.Clear()
        DS22EmpAllowance.Dispose()
    End Sub
    'finish
    Private Sub Compute_m22PayrollCycle_Update(ByVal vCompute() As String, ByVal Ds22PayRevision As DataSet, ByVal vComputeAmount() As Double,
    Optional ByVal vNormalHours As Double = 0, Optional ByVal vOT1_5Hours As Double = 0, Optional ByVal OT2Hours As Double = 0,
    Optional ByVal vNormalAmt As Double = 0, Optional ByVal vOT1_5Amt As Double = 0, Optional ByVal OT2Amt As Double = 0, Optional ByVal pLateDeductAmt As Double = 0,
    Optional ByVal vIncentiveAmount As Decimal = 0, Optional ByVal vIncentiveHours As Decimal = 0)
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        Dim LNcpfEmployee As Double = vComputeAmount(0)
        Dim LNcpfEmployer As Double = vComputeAmount(1)
        Dim LNcpfBase As Double = vComputeAmount(2)
        Dim LNoriCpfBase As Double = vComputeAmount(3)
        Dim LNcpfLimit As Double = vComputeAmount(4)
        Dim OrdinaryWages As Double = vComputeAmount(5) 'OW
        Dim AdditionalWages As Double = vComputeAmount(6)  'AW

        Dim LNbasicPay As Double, LNsdl As Double, LNsdlBase As Double, LNfwl As Double, LNfund As Double,
            LNallowance As Double, LNallowance_cpf As Double, LNdeduction As Double, LNns As Double, LNBonus As Double, LNadhoc As Double,
            LNcpfBase_YesLimit As Double = 0, LNcpfBase_NoLimit As Double = 0, LNnettPay As Double,
            LNbonusRef As Double, LNdirectorRef As Double, LNotRef As Double, LNdeductionCPF As Double,
            LNadditionRef As Double, LNnsRef As Double, LNreimbursementRef As Double,
            LNtransportRef As Double, LNentertainmentRef As Double, LNcommissionRef As Double,
            LNothersRef As Double, LNnotIr8aRef As Double,
            LNmeal As Double, LNtransport As Double, LNshift As Double, PayMethod As String = ""

        Dim LNREIMBURSEMENT As Decimal, LNGDEDUCT As Decimal

        'Retrieve various pay info
        LNbasicPay = Compute_m22PayrollCycleDet_SUM(vCompute, "BASIC")
        LNsdl = Compute_m22PayrollCycleDet_SUM(vCompute, "SDL")
        LNsdlBase = m22PayrollCycleDet_SUM_SdlBase(vStaffID, vPeriod, vCycle)
        LNfwl = Compute_m22PayrollCycleDet_SUM(vCompute, "FWL")
        LNfund = Compute_m22PayrollCycleDet_SUM(vCompute, "FUND")

        LNallowance = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE")
        LNallowance_cpf = Compute_m22PayrollCycleDet_SUM(vCompute, "ALLOWANCE", "CPF")
        LNdeduction = Compute_m22PayrollCycleDet_SUM(vCompute, "DEDUCTION")
        LNdeductionCPF = Compute_m22PayrollCycleDet_SUM(vCompute, "DEDUCTION-CPF")
        LNns = Compute_m22PayrollCycleDet_SUM(vCompute, "NS")
        LNBonus = Compute_m22PayrollCycleDet_SUM(vCompute, "BONUS", "BONUS")
        LNadhoc = Compute_m22PayrollCycleDet_SUM(vCompute, "ADHOC")

        'Retrieve meal, transport, shift
        LNmeal = Compute_m22PayrollCycleDet_SUM(vCompute, "MEAL")
        LNtransport = Compute_m22PayrollCycleDet_SUM(vCompute, "TRANSPORT")
        LNshift = Compute_m22PayrollCycleDet_SUM(vCompute, "SHIFT")

        LNREIMBURSEMENT = Compute_m22PayrollCycleDet_SUM(vCompute, "REIMBURSE")
        LNGDEDUCT = Compute_m22PayrollCycleDet_SUM(vCompute, "G-DEDUCT")

        LNnettPay = LNbasicPay + IIf(m03Staff_FundByEmployer(vStaffID), 0, LNfund) + LNallowance + LNdeduction + LNns + LNBonus + LNadhoc + LNmeal + LNtransport + LNshift - LNcpfEmployee + LNREIMBURSEMENT + LNGDEDUCT + vIncentiveAmount  ' + LNsdl + LNfwl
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
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("select PayMethod from m03Staff where StaffId='" & cls00Regional.String_Filter(vStaffID) & "'")
        If RowCount(ds) > 0 Then PayMethod = GetDsValue(ds, "PayMethod")
        ds.Clear()
        ds.Dispose()
        PayMethod = cls00Regional.String_Filter(PayMethod)
        cls00Connection.UpdateData(" update m22PayrollCycle set BasicPay=" & LNbasicPay & ",SDL=" & LNsdl & ",SDLbase=" & LNsdlBase &
                                            ",FWL=" & LNfwl & ",Fund=" & LNfund & ",Allowance=" & LNallowance & ",Allowance_Cpf=" & LNallowance_cpf & "," &
                                            "GDEDUCT=" & LNGDEDUCT & ",Deduction=" & LNdeduction & ",CPFDeduction=" & LNdeductionCPF & ",NS=" & LNns & ",Bonus=" & LNBonus & ",Adhoc=" & LNadhoc &
                                            ",CPFemployee=" & LNcpfEmployee & ",CPFemployer=" & LNcpfEmployer & ",CPFbase=" & LNcpfBase &
                                            ",OrdinaryWages=" & OrdinaryWages & ",AdditionalWages=" & AdditionalWages &
                                            ",OriCPFbase=" & LNoriCpfBase & ",CPFLimit=" & LNcpfLimit & ",NettPay=" & LNnettPay &
                                            ",NormalHours=" & vNormalHours & ",OT1_5Hours=" & vOT1_5Hours & ",OT2Hours=" & OT2Hours &
                                            ",NormalAmt=" & vNormalAmt & ",OT1_5Amt=" & vOT1_5Amt & ",OT2Amt=" & OT2Amt &
                                            ",IncentiveAmount=" & vIncentiveAmount & ",IncentiveHours=" & vIncentiveHours &
                                            ",Meal=" & LNmeal & ",Transport=" & LNtransport & ",Shift=" & LNshift & ",BonusRef=" & LNbonusRef &
                                            ",DirectorRef=" & LNdirectorRef & ",OtRef=" & LNotRef & ",AdditionRef=" & LNadditionRef & ",NSref=" & LNnsRef &
                                            ",Reimbursement=" & LNREIMBURSEMENT & ",ReimbursementRef=" & LNreimbursementRef & ",TransportRef=" & LNtransportRef &
                                            ",EntertainmentRef=" & LNentertainmentRef & ",CommissionRef =" & LNcommissionRef &
                                            ",OthersRef=" & LNothersRef & ",NotIr8aRef=" & LNnotIr8aRef & ",LateDeduct=" & pLateDeductAmt & ",PayMethod='" & PayMethod & "' " &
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
            Case "DEDUCTION"
                If vFeature <> "" Then
                    vSql = vSql & " AND RefCode IN (SELECT AllowanceCode FROM m22EmpAllowance WHERE " & vFeature & " = 1) "
                End If
            Case "ADHOC"
                If vFeature <> "" Then
                    vSql = vSql & " AND RefCode = '" & cls00Regional.String_Filter(vFeature) & "' "
                End If
            Case ""
                If vFeature <> "" Then
                    vSql = vSql & " AND RefCode IN (SELECT AllowanceCode FROM m22EmpAllowance WHERE " & vFeature & " = 1) "
                End If
        End Select

        vRsTemp = cls00Connection.getDataSet(vSql)

        If RowCount(vRsTemp) <= 0 Then
            Compute_m22PayrollCycleDet_SUM = 0
        Else
            Compute_m22PayrollCycleDet_SUM = Val(GetDsValue(vRsTemp, "sAmount"))
        End If

        If vTYPE = "DEDUCTION-CPF" Then
            cls00Connection.UpdateData("DELETE FROM m22PayrollCycleDet WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period LIKE '" & cls00Regional.String_Filter(vPeriod) & "%' AND Cycle LIKE '" & cls00Regional.String_Filter(vCycle) & "%' And (RefCode='DEDUCTION-CPF' OR Type='DEDUCTION-CPF')")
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
            LNfundAmount = m22Fund_Amount(LSfundcode, LNbase, vPeriod)
            If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, "FUND", LSfundcode, m22Fund_Description(LSfundcode, LNbase, vPeriod), 1, -LNfundAmount, -LNfundAmount, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
        End If
        New_Compute_Fund = (-1) * LNfundAmount
    End Function
    Function New_Compute_Fund2(ByVal vCompute() As String, ByVal vNeedInsert As Boolean, ByVal LSfundcode As String, ByVal OWAW_GROSSorCPF As Double) As Double
        New_Compute_Fund2 = 0
        Dim vStaffID As String = vCompute(0)
        Dim vPeriod As String = vCompute(1)
        Dim vCycle As String = vCompute(2)
        Dim LNfundAmount As Double = 0
        If LSfundcode <> "" Then
            Dim LNbase As Double = OWAW_GROSSorCPF
            LNfundAmount = m22Fund_Amount(LSfundcode, LNbase, vPeriod)
            If vNeedInsert Then Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now, "FUND", LSfundcode, m22Fund_Description(LSfundcode, LNbase, vPeriod), 1, -LNfundAmount, -LNfundAmount, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
        End If
        New_Compute_Fund2 = (-1) * LNfundAmount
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
    Public Sub Compute_m22Payroll_CPF(ByVal vCompute() As String, ByVal Ds22PayRevision As DataSet, ByRef vComputeAmount() As Double, Optional ByVal vComputeString() As String = Nothing, Optional ByVal isTotal As Boolean = False, Optional ByRef vTotalCalculateSalary As Decimal = 0)
        Dim vStaffID As String = vComputeString(0)
        Dim vPeriod As String = vComputeString(1)
        Dim vCycle As String = vComputeString(2)
        Dim vDateFrom As Date = CDate(vCompute(3))
        Dim vDateTo As Date = CDate(vCompute(4))

        vComputeAmount(0) = 0 'LNcpfEmployee
        vComputeAmount(1) = 0 'LNcpfEmployer
        vComputeAmount(2) = 0 'LNcpfBase
        vComputeAmount(3) = 0 'LNoriCpfBase
        vComputeAmount(4) = 0 'LNcpfLimit
        ' Dim OW As Double = vComputeAmount(5) 'OrdinaryWages
        Dim OW As Double
        If isTotal = True Then
            OW = vComputeAmount(7)
        Else
            OW = vComputeAmount(7)
        End If
        Dim AW As Double = vComputeAmount(6) 'AdditionalWages

        Dim LNcpfEmployee As Double = 0
        Dim LNcpfEmployer As Double = 0
        Dim dsDet, dsAllowance As New DataSet

        Dim LNcpfBase As Double

        LNcpfBase = OW

        vGrossPay = OW + AW

        If isTotal = True Then
            Dim ds1st As New DataSet
            ds1st = cls00Connection.getDataSet("select BasicPay,CPFBase from m22PayrollCycle where STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='1ST' ")
            If RowCount(ds1st) > 0 Then
                LNcpfBase = LNcpfBase + Val(GetDsValue(ds1st, "CPFBase"))
            End If
        End If
        vTotalCalculateSalary = LNcpfBase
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
            Ages = cls00Regional.Number_AgeExact(CDate(GetDsValue(DsStaff, "dateofbirth")), vDateFrom)
        End If
        DsStaff.Clear() : DsStaff.Dispose()

        If Ages <= 0 Then
            If GetDsValue(Ds22PayRevision, "CPFsub") = "" Then ProcessErrorCode(vStaffID, vPeriod, vCycle, "CPF") : Exit Sub
            vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22CPF  WHERE REFSQLCODE=" & GetDsValue(vRsTemp, "Code") & " and CPFsub = '" & cls00Regional.String_Filter(GetDsValue(Ds22PayRevision, "CPFsub")) & "'  and CPFgroup='" & cls00Regional.String_Filter(GetDsValue(Ds22PayRevision, "CPFGroup")) & "' ")
        Else
            vRsTemp = cls00Connection.getDataSet("SELECT * FROM m22CPF  WHERE REFSQLCODE=" & GetDsValue(vRsTemp, "Code") & " and startage<= " & Ages & " and " & Ages & "< endage and CPFgroup='" & cls00Regional.String_Filter(GetDsValue(Ds22PayRevision, "CPFGroup")) & "' ")
        End If
        If RowCount(vRsTemp) <= 0 Then ProcessErrorCode(vStaffID, vPeriod, vCycle, "CPF") : Exit Sub

        Dim Contribution As Double = 0

        vUpperLimit = Val(GetDsValue(vRsTemp, "UpperLimit"))

        If LNcpfBase <= vUpperLimit Then
            LNcpfBase = LNcpfBase + AW
        Else
            LNcpfBase = vUpperLimit + AW
        End If

        Dim LNannualLimit As Double = vUpperLimit * 17
        Dim DsPREVIOUS_CPF_SUM As New DataSet, PREVIOUS_CPF_SUM As Double = 0, vBalance As Double = 0, LNperiod As String = Left(vPeriod, 4)
        DsPREVIOUS_CPF_SUM = cls00Connection.getDataSet("SELECT SUM(ISNULL(OriCpfBase,0)) As nCpf FROM m22PayrollCycle WHERE StaffID = '" & cls00Regional.String_Filter(vStaffID) & "' AND Period LIKE '" & LNperiod & "%' AND Period <= '" & cls00Regional.String_Filter(vPeriod) & "' ")
        PREVIOUS_CPF_SUM = Val(GetDsValue(DsPREVIOUS_CPF_SUM, "nCpf"))
        If PREVIOUS_CPF_SUM >= LNannualLimit Then
            GoTo CalOver
        Else
            vBalance = LNannualLimit - PREVIOUS_CPF_SUM
        End If
        DsPREVIOUS_CPF_SUM.Clear() : DsPREVIOUS_CPF_SUM.Dispose()

        If LNcpfBase <= Val(GetDsValue(vRsTemp, "Wage1Less")) Then
            LNcpfEmployer = 0
            LNcpfEmployee = 0
        ElseIf LNcpfBase > Val(GetDsValue(vRsTemp, "Wage2Greater")) And LNcpfBase <= Val(GetDsValue(vRsTemp, "Wage2Less")) Then

            If Val(GetDsValue(vRsTemp, "StartAge")) < 35 Then
                Contribution = LNcpfBase * (Val(GetDsValue(vRsTemp, "Emp2")) / 100)
            Else
                Contribution = (LNcpfBase - Val(GetDsValue(vRsTemp, "Emp2a2"))) * Val(GetDsValue(vRsTemp, "Emp2"))
            End If
            Contribution = cls00Regional.Number_Round(Contribution, 0)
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
            Contribution = cls00Regional.Number_Round(Contribution, 0)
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
            Contribution = cls00Regional.Number_Round(Contribution, 0)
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
            Contribution = cls00Regional.Number_Round(Contribution, 0)
            LNcpfEmployee = Val(GetDsValue(vRsTemp, "Amt5b1"))
            LNcpfEmployee = LNcpfEmployee + ((LNcpfBase - Val(GetDsValue(vRsTemp, "Amt5b3"))) * Val(GetDsValue(vRsTemp, "Amt5b2")))
            LNcpfEmployee = Int(LNcpfEmployee)
            LNcpfEmployer = Contribution - LNcpfEmployee

        ElseIf LNcpfBase > Val(GetDsValue(vRsTemp, "Wage6Greater")) And LNcpfBase <= Val(GetDsValue(vRsTemp, "UpperLimit")) Then

            Contribution = LNcpfBase * (Val(GetDsValue(vRsTemp, "Emp6a1")) / 100)
            Contribution = cls00Regional.Number_Round(Contribution, 0)
            LNcpfEmployee = LNcpfBase * (Val(GetDsValue(vRsTemp, "Amt6a1")) / 100)
            LNcpfEmployee = Int(LNcpfEmployee)
            LNcpfEmployer = Contribution - LNcpfEmployee
        ElseIf LNcpfBase > Val(GetDsValue(vRsTemp, "UpperLimit")) Then

            If OW >= Val(GetDsValue(vRsTemp, "UpperLimit")) Then 'And AW >= Val(GetDsValue(vRsTemp, "UpperLimit"))

                Contribution = Val(GetDsValue(vRsTemp, "UpperLimit")) * (Val(GetDsValue(vRsTemp, "Emp6a1")) / 100)
                Contribution = Contribution + (AW * (Val(GetDsValue(vRsTemp, "Emp6b")) / 100))
                Contribution = cls00Regional.Number_Round(Contribution, 0)
                LNcpfEmployee = Val(GetDsValue(vRsTemp, "UpperLimit")) * (Val(GetDsValue(vRsTemp, "Amt6a1")) / 100)
                LNcpfEmployee = LNcpfEmployee + (AW * (Val(GetDsValue(vRsTemp, "Amt6b")) / 100))
                LNcpfEmployee = Int(LNcpfEmployee)
                LNcpfEmployer = Contribution - LNcpfEmployee

            ElseIf OW < Val(GetDsValue(vRsTemp, "UpperLimit")) Then 'And AW >= Val(GetDsValue(vRsTemp, "UpperLimit"))

                Contribution = OW * (Val(GetDsValue(vRsTemp, "Emp6a1")) / 100)
                Contribution = Contribution + (AW * (Val(GetDsValue(vRsTemp, "Emp6b")) / 100))
                Contribution = cls00Regional.Number_Round(Contribution, 0)
                LNcpfEmployee = OW * (Val(GetDsValue(vRsTemp, "Amt6a1")) / 100)
                LNcpfEmployee = LNcpfEmployee + (AW * (Val(GetDsValue(vRsTemp, "Amt6b")) / 100))
                LNcpfEmployee = Int(LNcpfEmployee)
                LNcpfEmployer = Contribution - LNcpfEmployee

            End If

        Else
            LNcpfEmployer = 0
            LNcpfEmployee = 0
        End If

        If Contribution >= vBalance Then
            LNcpfEmployee = LNcpfEmployee * (vBalance / Contribution)
            LNcpfEmployee = Int(LNcpfEmployee)
            vBalance = cls00Regional.Number_Round(vBalance, 0)
            LNcpfEmployer = vBalance - LNcpfEmployee
        End If


        Dim dsPayCyc1st As New DataSet
        dsPayCyc1st = cls00Connection.getDataSet("select CPFemployee,CPFemployer,CPFbase from m22PayrollCycle where STAFFID='" & cls00Regional.String_Filter(vStaffID) & "' AND PERIOD='" & cls00Regional.String_Filter(vPeriod) & "' AND CYCLE='1ST' ")
        Dim cpfEmployee1ST, cpfEmployer1ST, cpfBase1ST As Decimal
        cpfEmployee1ST = 0
        cpfEmployer1ST = 0
        cpfBase1ST = 0
        If RowCount(dsPayCyc1st) > 0 Then
            cpfEmployee1ST = Val(GetDsValue(dsPayCyc1st, "CPFemployee"))
            cpfEmployer1ST = Val(GetDsValue(dsPayCyc1st, "CPFemployer"))
        End If

        'INSERT EMPLOYEE CPF AMOUNT IN THE PAYROLL DETAILS
        If LNcpfEmployee - cpfEmployee1ST <> 0 Then
            Call m22PayrollCycleDet_Insert(vStaffID, vPeriod, vCycle, Now.Date, "CPF", "CPF", "CPF CONTRIBUTION OF EMPLOYEE", 1, -LNcpfEmployee, -LNcpfEmployee, 0, "", "", "", vYearOfAssessment:=Val(Strings.Left(vPeriod, 4)) + 1)
        End If

CalOver:
        vComputeAmount(0) = LNcpfEmployee
        vComputeAmount(1) = LNcpfEmployer
        vComputeAmount(2) = LNcpfBase
        vComputeAmount(3) = 0 'LNoriCpfBase
        vComputeAmount(4) = 0 'LNcpfLimit

    End Sub

    Public Function getGrossPay() As Decimal
        Return vGrossPay
    End Function

    Public Sub pProcessIR8A(YearOfAssessment As String)
        Try

            'CLEAR OFF TABLE BEFORE PROCESSING IR8A
            cls00Connection.UpdateData("TRUNCATE TABLE m22IR8A")

            'INSERT STAFF RECORDS TO m22IR8A TABLE FROM m22PayrollCycleDet
            cls00Connection.UpdateData("insert into m22IR8A (StaffID,YearOfAssessment) (select StaffID,'" & YearOfAssessment & "' from m22PayrollCycleDet " _
                                       & "where YearOfAssessment='" & YearOfAssessment & "' group by StaffID)")

            'SET ALL THE FIELDS OF m22IR8A TABLE TO ZERO
            cls00Connection.UpdateData("update m22IR8A set GrossSalary=0,Fees=0,LeavePay=0,AdditionalWage=0,OTPay=0,Bonus=0,DirectorFee=0," _
                                       & "TransportAllowance=0,EntertainmentAllowance=0,OtherAllowance=0,Commission=0,Pension=0,Gratuity=0," _
                                       & "NoticePay=0,ExgratiaPay=0,OtherLumpSum=0,CompensationForLossOfOffice=0,PensionProvidentBefore1992=0," _
                                       & "PensionProvidentFundAfter1992=0,PensioProvidentFundOutsideSingapore=0,CPFExcessContribution=0," _
                                       & "GainsOnStockShares=0,BenefitInKind=0,EmployeeCompulsoryContributionCPF=0," _
                                       & "EmployeeCompulsaryContributionPension=0,EmployeeCompulsaryContributionFund=0,DonationDeductionFund=0," _
                                       & "ContributionDeductionFund=0,LifeInsuranceDeductionPremium=0")

            'DROP VIEW FOR BASIC PAY
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleBasic') BEGIN drop view v22PayrollCycleBasic END")

            'CREATE VIEW FOR BASIC PAY
            cls00Connection.UpdateData("create view v22PayrollCycleBasic as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalBasicPay " _
                                       & "from m22IR8A A inner join m22PayrollCycleDet B on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
                                       & "LEFT OUTER JOIN m22EmpAllowance C " _
                                       & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
                                       & "where B.Type in ('BASIC','G-DEDUCT','INCENTIVE') Or (B.Type='ADHOC' AND B.RefCode='DEDUCTION') Or (IsNull(C.DeductNationService, 0)<>0) group by B.StaffID,B.YearOfAssessment")

            'UPDATE BASIC PAY AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.GrossSalary=B.TotalBasicPay from m22IR8A A inner join v22PayrollCycleBasic B on A.StaffID=B.StaffID " _
                                       & "and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR ADDITIONAL WAGE
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleAdditionalWage') BEGIN drop view v22PayrollCycleAdditionalWage END")

            'CREATE VIEW FOR ADDITIONAL WAGE
            cls00Connection.UpdateData("create view v22PayrollCycleAdditionalWage as " _
            & "select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalAdditionalWage from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.Additional=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE ADDITIONAL WAGE AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.AdditionalWage=B.TotalAdditionalWage from m22IR8A A inner join v22PayrollCycleAdditionalWage B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR OT PAY
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleOTPay') BEGIN drop view v22PayrollCycleOTPay END")

            'CREATE VIEW FOR OT PAY
            cls00Connection.UpdateData("create view v22PayrollCycleOTPay as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalOTPay from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "where B.Type='ADHOC' and B.RefCode='OT' " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE OT PAY AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.OTPay=B.TotalOTPay from m22IR8A A inner join v22PayrollCycleOTPay B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment")

            'DROP VIEW FOR BONUS
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleBonus') BEGIN drop view v22PayrollCycleBonus END")

            'CREATE VIEW FOR BONUS / ALLOWANCE
            cls00Connection.UpdateData("create view v22PayrollCycleBonus as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalBonus from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where (B.Type='ALLOWANCE' or B.Type='BONUS') and C.chkIR8A=1 and C.Bonus=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE BONUS AMOUNT TO M88IR8A TABLE
            cls00Connection.UpdateData("update A set A.Bonus=B.TotalBonus from m22IR8A A inner join v22PayrollCycleBonus B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR DIRECTOR FEE
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleDirectorFee') BEGIN drop view v22PayrollCycleDirectorFee END")

            'CREATE VIEW FOR DIRECTOR FEE
            cls00Connection.UpdateData("create view v22PayrollCycleDirectorFee as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalDirectorFee from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.Director=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE DIRECTOR FEE AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.DirectorFee=B.TotalDirectorFee from m22IR8A A inner join v22PayrollCycleDirectorFee B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR TRANSPORT ALLOWACE
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleTransport') BEGIN drop view v22PayrollCycleTransport END")

            'CREATE VIEW FOR TRANSPORT ALLOWANCE
            cls00Connection.UpdateData("create view v22PayrollCycleTransport as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalTransport from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.Transport=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE TRANSPORT AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.TransportAllowance=B.TotalTransport from m22IR8A A inner join v22PayrollCycleTransport B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment")

            'DROP VIEW FOR TRANSPORT ALLOWANCE ADDITIONAL
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleTransportAdd') BEGIN drop view v22PayrollCycleTransportAdd END")

            'CREATE VIEW FOR TRANSPORT ALLOWANCE ADDITIONAL
            cls00Connection.UpdateData("create view v22PayrollCycleTransportAdd as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalTransportAdd from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "where B.Type='TRANSPORT' " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE TRANSPORT ALLOWANCE ADDITIONAL AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.TransportAllowance=A.TransportAllowance+B.TotalTransportAdd from m22IR8A A inner join v22PayrollCycleTransportAdd B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment")

            'DROP VIEW FOR ENTERTAINMENT ALLOWANCE
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleEntertainment') BEGIN drop view v22PayrollCycleEntertainment END")

            'CREATE VIEW FOR ENTERTAINMENT ALLOWANCE
            cls00Connection.UpdateData("create view v22PayrollCycleEntertainment as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalEntertainment from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.Entertainment=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE ENTERTAINMENT ALLOWANCE AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.EntertainmentAllowance=B.TotalEntertainment from m22IR8A A inner join v22PayrollCycleEntertainment B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR OTHER ALLOWANCE
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleOtherAllowance') BEGIN drop view v22PayrollCycleOtherAllowance END")

            'CREATE VIEW FOR OTHER ALLOWANCE
            cls00Connection.UpdateData("create view v22PayrollCycleOtherAllowance as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalOtherAllowance from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.AllowanceOthers=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE OTHER ALLOWANCE AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.OtherAllowance=B.TotalOtherAllowance from m22IR8A A inner join v22PayrollCycleOtherAllowance B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR COMMISSION
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleCommission') BEGIN drop view v22PayrollCycleCommission END")

            'CREATE VIEW FOR COMMISSION
            cls00Connection.UpdateData("create view v22PayrollCycleCommission as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalCommission from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.Commission=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE COMMISSION AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.Commission=B.TotalCommission from m22IR8A A inner join v22PayrollCycleCommission B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment")

            'DROP VIEW FOR PENSION
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCyclePension') BEGIN drop view v22PayrollCyclePension END")

            'CREATE VIEW FOR PENSION
            cls00Connection.UpdateData("create view v22PayrollCyclePension as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalPension from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.RetirePension=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE PENSION AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.Pension=B.TotalPension from m22IR8A A inner join v22PayrollCyclePension B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR GRATUITY
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleGratuity') BEGIN drop view v22PayrollCycleGratuity END")

            'CREATE VIEW FOR GRATUITY
            cls00Connection.UpdateData("create view v22PayrollCycleGratuity as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalGratuity from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.Gratuity=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE GRATUITY AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.Gratuity=B.TotalGratuity from m22IR8A A inner join v22PayrollCycleGratuity B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR NOTICE PAY
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleNoticePay') BEGIN drop view v22PayrollCycleNoticePay END")

            'CREATE VIEW FOR NOTICE PAY
            cls00Connection.UpdateData("create view v22PayrollCycleNoticePay as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalNoticePay from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.NoticePay=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE NOTICE PAY AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.NoticePay=B.TotalNoticePay from m22IR8A A inner join v22PayrollCycleNoticePay B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment")

            'DROP VIEW FOR EX-GRATIA PAY
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleExGratiaPay') BEGIN drop view v22PayrollCycleExGratiaPay END")

            'CREATE VIEW FOR EX-GRATIA PAY
            cls00Connection.UpdateData("create view v22PayrollCycleExGratiaPay as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalExGratiaPay from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.Exgratia=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE EX-GRATIA PAY AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.ExgratiaPay=B.TotalExGratiaPay from m22IR8A A inner join v22PayrollCycleExGratiaPay B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR OTHER LUMP SUM PAY 
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleOtherLumpSum') BEGIN drop view v22PayrollCycleOtherLumpSum END")

            'CREATE VIEW FOR OTHER LUMP SUM PAY
            cls00Connection.UpdateData("create view v22PayrollCycleOtherLumpSum as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalLumpSum from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.LumpSumOthers=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE OTHER LUMP SUM PAY AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.OtherLumpSum=B.TotalLumpSum from m22IR8A A inner join v22PayrollCycleOtherLumpSum B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR COMPENSATION PAY
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleCompensation') BEGIN drop view v22PayrollCycleCompensation END")

            'CREATE VIEW FOR COMPENSATION PAY
            cls00Connection.UpdateData("create view v22PayrollCycleCompensation as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalCompensation,C.IRASApproved,C.IRASApprovedDate from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.CompenLossOffice=1 " _
            & "group by B.StaffID,B.YearOfAssessment,C.IRASApproved,C.IRASApprovedDate")

            'UPDATE OTHER COMPENSATION AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.CompensationForLossOfOffice=B.TotalCompensation,A.IRASApproved=B.IRASApproved,A.IRASApprovedDate=B.IRASApprovedDate from m22IR8A A inner join v22PayrollCycleCompensation B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR STOCK SHARE
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleStockShare') BEGIN drop view v22PayrollCycleStockShare END")

            'CREATE VIEW FOR STOCK SHARE
            cls00Connection.UpdateData("create view v22PayrollCycleStockShare as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalStockShare from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and (C.Stock=1 or C.Interest=1 or C.ProfitOthers=1) " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE OTHER STOCK SHARE AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.GainsOnStockShares=B.TotalStockShare from m22IR8A A inner join v22PayrollCycleStockShare B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR BENEFIT IN KIND
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleBenefitInKind') BEGIN drop view v22PayrollCycleBenefitInKind END")

            'CREATE VIEW FOR BENEFIT IN KIND
            cls00Connection.UpdateData("create view v22PayrollCycleBenefitInKind as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalInKind from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and (C.Gifts=1 or C.Bereavement=1 or C.BeneFitsOthers=1) " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE BENEFIT IN KIND AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.BenefitInKind=B.TotalInKind from m22IR8A A inner join v22PayrollCycleBenefitInKind B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'UPDATE BENEFIT IN KIND AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.BenefitInKind=A.BenefitInKind+B.TotalBenefit from m22IR8A A inner join m22BenefitInKind B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.Year ")

            'DROP VIEW FOR COMPULSARY CONTRIBUTIONS CPF 
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleCompulsaryContributionCPF') BEGIN drop view v22PayrollCycleCompulsaryContributionCPF END")

            'CREATE VIEW FOR COMPULSARY CONTRIBUTIONS CPF 
            cls00Connection.UpdateData("create view v22PayrollCycleCompulsaryContributionCPF as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalCompulsaryContributionCPF from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.CompulsaryContribution=1 and C.CPF=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE COMPULSARY CONTRIBUTIONS CPF AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.EmployeeCompulsoryContributionCPF=B.TotalCompulsaryContributionCPF from m22IR8A A inner join v22PayrollCycleCompulsaryContributionCPF B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW COMPULSARY CONTRIBUTIONS FUND
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleCompulsaryContributionFund') BEGIN drop view v22PayrollCycleCompulsaryContributionFund END")

            'CREATE VIEW COMPULSARY CONTRIBUTIONS FUND
            cls00Connection.UpdateData("create view v22PayrollCycleCompulsaryContributionFund as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalCompulsaryContributionFund from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "left join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where (B.Type='DEDUCTION' and C.chkIR8A=1 and C.CompulsaryContribution=1 and C.Fund=1) " _
            & "or B.Type='CPF' " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE COMPULSARY CONTRIBUTIONS FUND AMOUNT TO m22IR8A TABLE
            cls00Connection.UpdateData("update A set A.EmployeeCompulsaryContributionPension=ABS(B.TotalCompulsaryContributionFund) from m22IR8A A inner join v22PayrollCycleCompulsaryContributionFund B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR DONATION FUND
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleDonation') BEGIN drop view v22PayrollCycleDonation END")

            'CREATE VIEW FOR DONATION FUND
            cls00Connection.UpdateData("create view v22PayrollCycleDonation as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalDonation from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and (B.Period=C.Period or C.Period='') and B.RefCode=C.AllowanceCode " _
            & "where (B.Type in ('FUND','ALLOWANCE','DEDUCTION') and B.Description NOT LIKE '%MOSQUE%BUILDING%FUND%' and C.chkIR8A=1 and C.Donation=1) " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE DONATION FUND AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.DonationDeductionFund=ABS(B.TotalDonation) from m22IR8A A inner join v22PayrollCycleDonation B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR DONATION FUND ADDITIONAL
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleDonationAdd') BEGIN drop view v22PayrollCycleDonationAdd END")

            'CREATE VIEW FOR DONATION FUND ADDITIONAL
            cls00Connection.UpdateData("create view v22PayrollCycleDonationAdd as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalDonationAdd from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "where B.Type='FUND' and B.Description NOT LIKE '%MOSQUE%BUILDING%FUND%' " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE DONATION FUND ADDITIONAL AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.DonationDeductionFund=A.DonationDeductionFund + ABS(B.TotalDonationAdd) from m22IR8A A inner join v22PayrollCycleDonationAdd B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment")

            'DROP VIEW FOR CONTRIBUTION
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleContribution') BEGIN drop view v22PayrollCycleContribution END")

            'CREATE VIEW FOR CONTRIBUTION
            cls00Connection.UpdateData("create view v22PayrollCycleContribution as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalContribution from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and (B.Period=C.Period or C.Period='') and B.RefCode=C.AllowanceCode " _
            & "where (B.Type='DEDUCTION' and C.chkIR8A=1 and C.Contributions=1) or " _
            & "( B.Type in ('FUND','ALLOWANCE','DEDUCTION','MBF') and B.Description LIKE '%MOSQUE%BUILDING%FUND%' )" _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE CONTRIBUTION AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.ContributionDeductionFund=ABS(B.TotalContribution) from m22IR8A A inner join v22PayrollCycleContribution B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            'DROP VIEW FOR CONTRIBUTION ADDITIONAL
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleContributionAdd') BEGIN drop view v22PayrollCycleContributionAdd END")

            'CREATE VIEW FOR CONTRIBUTION ADDITIONAL
            cls00Connection.UpdateData("create view v22PayrollCycleContributionAdd as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalContributionAdd from " _
            & "m22IR8A A inner join m22PayrollCycleDet B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment  " _
            & "where B.Type='FUND' and (B.RefCode LIKE 'MBF' or B.Description LIKE '%MOSQUE%BUILDING%FUND%') " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE CONTRIBUTION ADDITIONAL AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.ContributionDeductionFund=A.ContributionDeductionFund + ABS(B.TotalContributionAdd) from m22IR8A A inner join v22PayrollCycleContributionAdd B  " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment")

            'DROP VIEW FOR LIFE INSURANCE PREMIUM
            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleLifeInsurance') BEGIN drop view v22PayrollCycleLifeInsurance END")

            'CREATE VIEW FOR LIFE INSURANCE PREMIUM
            cls00Connection.UpdateData("create view v22PayrollCycleLifeInsurance as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalLifeInsurancePremium from " _
            & "m22IR8A A inner join m22PayrollCycleDet B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
            & "inner join m22EmpAllowance C " _
            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.LifeInsurancePremium=1 " _
            & "group by B.StaffID,B.YearOfAssessment")

            'UPDATE LIFE INSURANCE PREMIUM AMOUNT TO M22IR8A TABLE
            cls00Connection.UpdateData("update A set A.LifeInsuranceDeductionPremium=ABS(B.TotalLifeInsurancePremium) from m22IR8A A inner join v22PayrollCycleLifeInsurance B " _
            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")

            cls00Connection.UpdateData("IF EXISTS (SELECT * FROM INFORMATION_SCHEMA.VIEWS WHERE TABLE_NAME = 'v22PayrollCycleLeavePay') BEGIN drop view v22PayrollCycleLeavePay END")

            cls00Connection.UpdateData("create view v22PayrollCycleLeavePay as select B.StaffID,B.YearOfAssessment,SUM(B.Amount) as TotalLeavePay from " _
                            & "m22IR8A A inner join m22PayrollCycleDet B " _
                            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment " _
                            & "inner join m22EmpAllowance C " _
                            & "on B.StaffID=C.StaffID and B.Period=C.Period and B.Cycle=C.Cycle and B.RefCode=C.AllowanceCode " _
                            & "where B.Type='ALLOWANCE' and C.chkIR8A=1 and C.LeavePay=1 " _
                            & "group by B.StaffID,B.YearOfAssessment")

            cls00Connection.UpdateData("update A set A.LeavePay=ABS(B.TotalLeavePay) from m22IR8A A inner join v22PayrollCycleLeavePay B " _
                            & "on A.StaffID=B.StaffID and A.YearOfAssessment=B.YearOfAssessment ")
        Catch ex As Exception
            MsgBox("<f22ReportIR8A.pProcessIR8A> " & ex.Message)
        End Try
    End Sub

    Private Function pGet22CompAltSat(ByVal pComputationSQLCode As Decimal) As IList(Of Date)
        Dim lsSat As IList(Of Date) = New List(Of Date)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m22CompAltSat WHERE ComputationSQLCode=" & pComputationSQLCode)
        For i = 0 To RowCount(dsTmp) - 1
            lsSat.Add(CDate(GetDsValue(dsTmp, "WorkSat", i)))
        Next
        dsTmp.Clear()
        dsTmp.Dispose()

        pGet22CompAltSat = lsSat
    End Function

#End Region

#Region "ANL LEAVE"

    Public Sub CalculateLeaveBalance(ByVal pStaffID As String)
        Dim dsLeaveType As DataSet = cls00Connection.getDataSet("SELECT LeaveType FROM m17Leave WHERE StaffID=N'" & cls00Regional.String_Filter(pStaffID) & "' AND Status IN ('O', 'A') GROUP BY LeaveType ORDER BY LeaveType ")
        For i = 0 To RowCount(dsLeaveType) - 1

            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT Year(Date1) As CalYear FROM m17Leave WHERE StaffID=N'" & cls00Regional.String_Filter(pStaffID) & "' AND Status IN ('O', 'A') AND LeaveType=N'" & GetDsValue(dsLeaveType, "LeaveType", i) & "' GROUP BY Year(Date1) ORDER BY Year(Date1) ")
            For j = 0 To RowCount(dsTmp) - 1
                Call CalculateLeaveBalanceByYear(pStaffID, Val(GetDsValue(dsTmp, "CalYear", j)), GetDsValue(dsLeaveType, "LeaveType", i))
            Next

            dsTmp.Clear()
            dsTmp.Dispose()

        Next

        dsLeaveType.Clear()
        dsLeaveType.Dispose()

    End Sub

    Public Sub CalculateLeaveBalanceByYear(ByVal pStaffID As String, ByVal pYear As Integer, ByVal pLeaveType As String)
        Dim pBalance As Decimal = 0

        If cls00Common.pGetFiledValueBool("m17LeaveType", "ResetEveryYear", "LeaveType", pLeaveType, vpConnStr) Then
            pBalance = 0
        Else
            Dim dsPreviousYear As DataSet = cls00Connection.getDataSet("SELECT * FROM m17LeaveBalance WHERE StaffID=N'" & cls00Regional.String_Filter(pStaffID) & "' AND Year='" & cls00Regional.String_Filter(pYear - 1) & "' AND LeaveType=N'" & pLeaveType & "' ")
            If RowCount(dsPreviousYear) > 0 Then
                Dim Balance As Decimal = Val(GetDsValue(dsPreviousYear, "Balance")), BringForward As Decimal = Val(GetDsValue(dsPreviousYear, "BringForward"))
                pBalance = IIf(Balance < BringForward, Balance, BringForward)
            End If

            dsPreviousYear.Clear()
            dsPreviousYear.Dispose()
        End If

        Dim dsExists As DataSet = cls00Connection.getDataSet("SELECT * FROM m17LeaveBalance WHERE StaffID=N'" & cls00Regional.String_Filter(pStaffID) & "' AND Year='" & cls00Regional.String_Filter(pYear) & "' AND LeaveType=N'" & cls00Regional.String_Filter(pLeaveType) & "' ")
        If RowCount(dsExists) <= 0 Then
            cls00Connection.UpdateData("INSERT INTO m17LeaveBalance(StaffID, Year, LeaveType) Values(N'" & cls00Regional.String_Filter(pStaffID) & "', '" & cls00Regional.String_Filter(pYear) & "', N'" & cls00Regional.String_Filter(pLeaveType) & "')")
        End If

        dsExists.Clear()
        dsExists.Dispose()

        Call CalculateLeaveByYear(pStaffID, pYear, pBalance, pLeaveType)
    End Sub

    Public Sub CalculateLeaveByYear(ByVal pStaffID As String, ByVal pYear As Integer, ByVal pBalance As Decimal, ByVal pLeaveType As String)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m17Leave WHERE StaffID=N'" & cls00Regional.String_Filter(pStaffID) & "' AND Status IN ('O', 'A') AND LeaveType='" & cls00Regional.String_Filter(pLeaveType) & "' AND Year(Date1)='" & pYear & "' ORDER BY Date1 ")
        Dim Balance As Decimal = pBalance
        For i = 0 To RowCount(dsTmp) - 1
            Balance = Balance + Val(GetDsValue(dsTmp, "ADLdays", i)) - Val(GetDsValue(dsTmp, "DeductDays", i))
            cls00Connection.UpdateData("UPDATE m17Leave SET LeaveBal=" & Balance & ", WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "' WHERE CODE=" & Val(GetDsValue(dsTmp, "CODE", i)) & " ")
        Next

        dsTmp.Clear()
        dsTmp.Dispose()

        Dim BringForward As Decimal = 99999
        If vppLimitBalanceLeaveBringForward AndAlso pLeaveType = "ANL" Then
            BringForward = Val(cls00Common.pGetFiledValue("m03Staff", "MaxBringForward", "StaffID", pStaffID, vpConnStr))
        End If

        cls00Connection.UpdateData("UPDATE m17LeaveBalance SET Balance=" & Balance & ", BringForward=" & BringForward & " WHERE StaffID=N'" & cls00Regional.String_Filter(pStaffID) & "' AND Year='" & cls00Regional.String_Filter(pYear) & "'")

    End Sub

    Public Sub pSetCPFgroup(ByVal dsEmployee As DataSet, ByVal pPeriod As String)
        If pPeriod = "" Then Exit Sub
        Dim PRIssueDate = GetDsValue(dsEmployee, "PRIssueDate")

        If IsDate(PRIssueDate) Then
            Dim connection As New SqlConnection(vpConnStr)
            connection.Open()

            Try
                Dim strSqlUpdate As String = ""
                Dim dtIssued As DateTime = CDate(PRIssueDate)
                Dim strPRNum As String = ""

                Dim yearPeriod As Integer = Strings.Left(pPeriod, 4)
                Dim monthPeriod As Integer = Strings.Right(pPeriod, 2)

                Dim yearIssue As Integer = dtIssued.Year
                Dim monthIssue As Integer = dtIssued.Month

                For x = 0 To 2
                    If yearPeriod > (yearIssue + x) OrElse (yearPeriod = (yearIssue + x) AndAlso monthPeriod >= monthIssue) Then
                        strPRNum = "PR" & (x + 1).ToString()
                    Else
                        Exit For
                    End If
                Next

                Dim Ds22PayRevision As New DataSet
                Ds22PayRevision = cls00Connection.getDataSet("select top 1 * from m22PayRevision where EffectPeriod<='" & cls00Regional.String_Filter(pPeriod) &
                                                             "' and staffid='" & cls00Regional.String_Filter(GetDsValue(dsEmployee, "STAFFID")) &
                                                             "' order by EffectPeriod desc, EffectDate DESC, EntryDate DESC")
                If RowCount(Ds22PayRevision) <= 0 Then
                    Exit Sub
                End If

                strSqlUpdate = strSqlUpdate & "update m22PayRevision SET CPFgroup = '" & strPRNum & "' where code='" & GetDsValue(Ds22PayRevision, "code") & "' " &
                               " and CPFYN='Y';"

                strSqlUpdate = strSqlUpdate & "UPDATE m03Staff SET CPFgroup = '" & strPRNum & "' where code='" & GetDsValue(dsEmployee, "code") & "' " &
                               " and CPFYN='Y';"

                Dim cmdSqlInsert As SqlCommand = connection.CreateCommand()
                cmdSqlInsert.CommandText = strSqlUpdate
                cmdSqlInsert.ExecuteNonQuery()

            Catch ex As Exception
                MsgBox("<z22PayRoll.pSetCPFgroup> " & ex.Message)
            Finally
                connection.Close()
                connection.Dispose()
            End Try
        Else
            Exit Sub
        End If

    End Sub
#End Region

End Class

