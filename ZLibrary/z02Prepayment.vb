Imports System.Windows.Forms
Imports System.Data.SqlClient

Public Class z02Prepayment
    Public Sub m02Prepayment_GenPayv(ByVal pCode As Decimal, ByVal pPaymentDate As String, ByVal pBankID As String, ByVal pPaymentType As String, ByVal pChequeDate As String, ByVal pCheque As String, ByVal pLedgerCode As String, ByVal Amount As Decimal)
        Try
            Dim intSqlCode As Integer = cls02Payv.InitSqlCode("m02Payv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            If intSqlCode = 0 Then Exit Sub

            Dim voucherNumber, CalendarPeriod, GlPeriod, ContactType, CustomerCode, PaymentTo, ContactTypeAcc, CustomerCodeAcc, PaymentToAcc, PaymentDate, BankID, Cheque, ChequeDate, ChequeCurrency, LedgerCode, LedgerName, Comments, PaymentType As String
            Dim BankExchangeRate, BankAmount, ChequeAmount, ExchangeRate As Decimal
            Dim Addr1, Addr2, Addr3, Addr4, EntryStaff, EntryDate, RentalItem, DateStart, DateEnd, CostType, ComputerName As String
            Dim RefType, CostCode, ItemSubCode, ItemCode, Description, Currency, GST As String
            Dim GstOriginal, TaxBase, UnitBase, UnitOriginal, ValueBase, ValueOriginal, AppliedBase, AppliedOriginal, GSTRate, GstBase As Decimal

            CalendarPeriod = cls00Regional.Period_Calendar(pPaymentDate)
            GlPeriod = cls00Regional.Period_Accounting(CalendarPeriod)

            Dim isUnique As Boolean = False, dsTemp As New DataSet
            voucherNumber = ""
            Do While isUnique = False
                voucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("PAYV", pBankID), vppDocWidthPayv, CalendarPeriod)
                dsTemp = cls00Connection.getDataSet("select 1 from m02Payv where VoucherNumber='" & cls00Regional.String_Filter(voucherNumber) & "'")
                If RowCount(dsTemp) <= 0 Then
                    isUnique = True
                    Exit Do
                End If
            Loop
            Dim dsLength As New DataSet
            dsLength = pGetTableFields("m02Payv", vpConnStr)
            EntryStaff = Strings.Left(cls00Regional.String_Filter(vpStaffId), pGetFieldLength(dsLength, "StaffID"))
            EntryDate = "convert(datetime,'" & Now.ToString("dd/MM/yyyy HH:mm") & "',103)"
            ContactType = ""
            ContactTypeAcc = ""
            CustomerCode = ""
            CustomerCodeAcc = ""
            PaymentTo = ""
            PaymentToAcc = ""
            ChequeAmount = 0
            RentalItem = ""
            DateStart = ""
            DateEnd = ""
            CostType = ""
            dsTemp = cls00Connection.getDataSet("select * from m02PrePayment where code=" & pCode)
            RefType = ""
            CostCode = ""
            ItemSubCode = ""
            ItemCode = ""
            GstOriginal = 0
            UnitBase = 0
            UnitOriginal = 0
            ValueBase = 0
            ValueOriginal = 0
            AppliedBase = 0
            AppliedOriginal = 0
            GST = ""
            GSTRate = 0
            If RowCount(dsTemp) > 0 Then
                ContactType = GetDsValue(dsTemp, "ContactType")
                ContactTypeAcc = GetDsValue(dsTemp, "ContactType")
                CustomerCode = GetDsValue(dsTemp, "ContactID")
                CustomerCodeAcc = GetDsValue(dsTemp, "ContactID")
                PaymentTo = GetDsValue(dsTemp, "ContactName")
                PaymentToAcc = GetDsValue(dsTemp, "ContactName")
                ChequeAmount = Amount
                RentalItem = GetDsValue(dsTemp, "RentalItem")
                CostType = GetDsValue(dsTemp, "CostType")
                If IsDate(GetDsValue(dsTemp, "DateStart")) Then DateStart = CDate(GetDsValue(dsTemp, "DateStart")).ToString("dd/MM/yyyy")
                If IsDate(GetDsValue(dsTemp, "DateEnd")) Then DateEnd = CDate(GetDsValue(dsTemp, "DateEnd")).ToString("dd/MM/yyyy")
                'detail
                RefType = GetDsValue(dsTemp, "RefType")
                CostCode = GetDsValue(dsTemp, "SerialNo")
                ItemSubCode = GetDsValue(dsTemp, "RentalItem")
                ItemCode = GetDsValue(dsTemp, "PrePaymentID")

                GST = GetDsValue(dsTemp, "GSTType")
                GSTRate = Val(GetDsValue(dsTemp, "GSTRate"))

                AppliedBase = Amount
                AppliedOriginal = Amount
                If GSTRate <> 0 Then
                    GstOriginal = Amount - (Amount / (GSTRate + 100) * 100)
                    GstBase = Amount - (Amount / (GSTRate + 100) * 100)
                Else
                    GstOriginal = 0
                    GstBase = 0
                End If

                UnitBase = AppliedBase - GstBase
                ValueBase = AppliedBase - GstBase

                UnitOriginal = AppliedOriginal - GstOriginal
                ValueOriginal = AppliedOriginal - GstOriginal

            End If

            Addr1 = ""
            Addr2 = ""
            Addr3 = ""
            Addr4 = ""
            If ContactType.Trim <> "" And CustomerCode.Trim <> "" Then
                dsTemp = cls00Connection.getDataSet("select  * from m03ContactMaster where ContType=N'" & cls00Regional.String_Filter(ContactType) & "' and ContID=N'" & cls00Regional.String_Filter(CustomerCode) & "' ")
                If RowCount(dsTemp) > 0 Then
                    Addr1 = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsTemp, "ContBILLAddress1")), pGetFieldLength(dsLength, "Addr1"))
                    Addr2 = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsTemp, "ContBILLStreet")), pGetFieldLength(dsLength, "Addr2"))
                    Addr3 = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsTemp, "ContBILLBuilding")), pGetFieldLength(dsLength, "Addr3"))
                    Addr4 = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsTemp, "ContBILLCountry")), pGetFieldLength(dsLength, "Addr4"))
                End If
            End If

            PaymentDate = "convert(datetime,'" & pPaymentDate & "',103)"
            ChequeDate = "convert(datetime,'" & pChequeDate & "',103)"
            BankID = Strings.Left(cls00Regional.String_Filter(pBankID), pGetFieldLength(dsLength, "BankID"))
            Cheque = Strings.Left(cls00Regional.String_Filter(pCheque), pGetFieldLength(dsLength, "Cheque"))
            ChequeCurrency = Strings.Left(cls00Regional.String_Filter(vppCurrAp), pGetFieldLength(dsLength, "ChequeCurrency"))
            voucherNumber = Strings.Left(cls00Regional.String_Filter(voucherNumber), pGetFieldLength(dsLength, "voucherNumber"))
            ExchangeRate = 1
            LedgerCode = Strings.Left(cls00Regional.String_Filter(pLedgerCode), pGetFieldLength(dsLength, "LedgerCode"))
            LedgerName = ""
            If LedgerCode.Trim <> "" Then
                dsTemp = cls00Connection.getDataSet("select LedgerName from m02ChartOfAccounts where LedgerCode=N'" & cls00Regional.String_Filter(LedgerCode) & "'")
                If RowCount(dsTemp) > 0 Then
                    LedgerName = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsTemp, "LedgerName")), pGetFieldLength(dsLength, "LedgerName"))
                End If
            End If
            Comments = "Prepayment For " & RentalItem & " from " & DateStart & " to " & DateEnd & vbCrLf & "Cost Type : " & CostType
            Comments = Strings.Left(cls00Regional.String_Filter(Comments), pGetFieldLength(dsLength, "Comments"))
            PaymentType = Strings.Left(cls00Regional.String_Filter(pPaymentType), pGetFieldLength(dsLength, "PaymentType"))
            BankExchangeRate = 1

            BankAmount = Math.Round(ChequeAmount * BankExchangeRate + vpMini, 2)
            ComputerName = Strings.Left(cls00Regional.String_Filter(SystemInformation.ComputerName), pGetFieldLength(dsLength, "LastEditDevice"))


            Dim sqlStr As String = "update m02Payv set   VoucherNumber=N'" & voucherNumber & "',CalendarPeriod=N'" & CalendarPeriod & "',GlPeriod=N'" & GlPeriod & "',PostStatus='O',GLStatus='O',BankStatus='O'"
            sqlStr = sqlStr & ",ContactType=N'" & ContactType & "',CustomerCode=N'" & CustomerCode & "', PaymentTo=N'" & PaymentTo & "', ContactTypeAcc=N'" & ContactTypeAcc & "', CustomerCodeAcc=N'" & CustomerCodeAcc & "', PaymentToAcc=N'" & PaymentToAcc & "', PaymentDate=" & PaymentDate
            sqlStr = sqlStr & ", BankID=N'" & BankID & "', Cheque=N'" & Cheque & "', ChequeDate=" & ChequeDate & ", ChequeCurrency=N'" & ChequeCurrency & "', ChequeAmount=" & ChequeAmount & ", ExchangeRate=" & ExchangeRate & ""
            sqlStr = sqlStr & ",LedgerCode=N'" & LedgerCode & "', LedgerName=N'" & LedgerName & "', Comments=N'" & Comments & "', PaymentType=N'" & PaymentType & "',BankExchangeRate=" & BankExchangeRate & ", BankAmount=" & BankAmount
            sqlStr = sqlStr & ",CFStatus='O',FilePeriod=N'" & CalendarPeriod & "',SubmitStatus='O',ApprovalStatus='O',IssueStatus='O',FS='O', Addr1=N'" & Addr1 & "', Addr2=N'" & Addr2 & "', Addr3=N'" & Addr3 & "', Addr4=N'" & Addr4 & "'"
            sqlStr = sqlStr & ",FlowFrom='ZS',FlowTo='ZS',EditSource='ZS',LastEditDevice=N'" & ComputerName & "',WebFlowFrom='ZS',WebFlowTo='ZS',WebEditSource='ZS',WebLastEditDevice=N'" & ComputerName & "',StaffId=N'" & EntryStaff & "',EntryDate=" & EntryDate & ",LastAddEditStaff=N'" & EntryStaff & "',LastAddEdit=" & EntryDate
            sqlStr = sqlStr & "   where code=" & intSqlCode
            cls00Connection.UpdateData(sqlStr)
            Dim PAYVCode As Integer = intSqlCode
            Call cls00Common.pProcessNullFields("m02Payv", vpConnStr, "code=" & intSqlCode)

            dsLength = pGetTableFields("m02PayvDet", vpConnStr)
            'detail
            intSqlCode = cls02Payv.InitSqlCode("m02PayvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCode <> 0 Then
                Description = "Prepayment for " & ItemSubCode & " - " & CostCode
                Description = Strings.Left(cls00Regional.String_Filter(Description), pGetFieldLength(dsLength, "Description"))
                Currency = Strings.Left(cls00Regional.String_Filter(vppCurrAp), pGetFieldLength(dsLength, "Currency"))
                LedgerCode = ""
                LedgerName = ""
                If RefType.Trim <> "" Then
                    dsTemp = cls00Connection.getDataSet("select B.LedgerCode,B.LedgerName from m02RefMonitor A left join m02ChartOfAccounts B on A.LedgerCode=B.LedgerCode   where A.RefType=N'" & cls00Regional.String_Filter(RefType) & "'")
                    If RowCount(dsTemp) > 0 Then
                        LedgerCode = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsTemp, "LedgerCode")), pGetFieldLength(dsLength, "LedgerCode"))
                        LedgerName = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsTemp, "LedgerName")), pGetFieldLength(dsLength, "LedgerName"))
                    End If
                End If
                sqlStr = "update m02PayvDet set VoucherNumber=N'" & voucherNumber & "',SubCode='PPMT',RefType=N'" & RefType & "',CostCode=N'" & CostCode & "',ItemSubCode=N'" & ItemSubCode & "',ItemCode=N'" & ItemCode & "',Description=N'" & Description & "',Quantity=1,Currency=N'" & Currency & "'"
                sqlStr = sqlStr & ",ExchangeRate=1,GstOriginal=" & GstOriginal & ",TaxBase=" & ValueBase & ",UnitBase=" & UnitBase & ",GstBase=" & GstBase & ",UnitOriginal=" & UnitOriginal & ",ValueBase=" & ValueBase & ",ValueOriginal=" & ValueOriginal
                sqlStr = sqlStr & ",AppliedBase=" & AppliedBase & ",AppliedOriginal=" & AppliedOriginal & ",GST=N'" & GST & "',GSTRate=" & GSTRate & ",LedgerCode=N'" & LedgerCode & "',LedgerName=N'" & LedgerName & "' where code = " & intSqlCode
                cls00Connection.UpdateData(sqlStr)
                Call cls00Common.pProcessNullFields("m02PayvDet", vpConnStr, "code=" & intSqlCode)
            End If

            Call cls02GL.UpdateHeader(voucherNumber, "PAYV", vpCompanyNo)
            Call Global.z02Payv.m02payv.M02PAYV_UPDATE(PAYVCode.ToString, False)
        Catch ex As Exception
            MsgBox("<z02Prepayment.m02Prepayment_GenPayv> " & ex.Message)
        End Try
    End Sub

    Public Function Prepayment_GetValidAmount(ByVal PrepaymentID As String) As Decimal
        Try
            Prepayment_GetValidAmount = 0
            Dim dsPrepayment As DataSet = cls00Connection.getDataSet("Select * from m02Prepayment where PrepaymentID = '" & cls00Regional.String_Filter(PrepaymentID) & "' ")
            If RowCount(dsPrepayment) <= 0 Then

                Exit Function
            End If
            Dim dsPrepaymentTrans As DataSet = cls00Connection.getDataSet("Select Sum(Debit) as TotalDebit from m02PrePaymentTrans where PrepaymentID = '" & cls00Regional.String_Filter(PrepaymentID) & "' ")
            Dim ValidAmt As Decimal = 0
            ValidAmt = Val(GetDsValue(dsPrepayment, "AppliedAmount")) - Val(GetDsValue(dsPrepaymentTrans, "TotalDebit"))
            dsPrepayment.Clear()
            dsPrepayment.Dispose()
            dsPrepaymentTrans.Clear()
            dsPrepaymentTrans.Dispose()

            Prepayment_GetValidAmount = ValidAmt
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Prepayment_CheckValidAmount(ByVal PrepaymentID As String, ByVal Amount As Decimal) As Boolean
        Try
            Prepayment_CheckValidAmount = False
            Dim dsPrepayment As DataSet = cls00Connection.getDataSet("Select * from m02Prepayment where PrepaymentID = '" & cls00Regional.String_Filter(PrepaymentID) & "' ")
            If RowCount(dsPrepayment) <= 0 Then
                Prepayment_CheckValidAmount = False
                Exit Function
            End If
            Dim dsPrepaymentTrans As DataSet = cls00Connection.getDataSet("Select Sum(Debit) as TotalDebit from m02PrePaymentTrans where PrepaymentID = '" & cls00Regional.String_Filter(PrepaymentID) & "' ")
            Dim ValidAmt As Decimal = Val(GetDsValue(dsPrepayment, "AppliedAmount")) - Val(GetDsValue(dsPrepaymentTrans, "TotalDebit"))

            If Amount > ValidAmt Then
                Prepayment_CheckValidAmount = False
            Else
                Prepayment_CheckValidAmount = True
            End If

            dsPrepayment.Clear()
            dsPrepayment.Dispose()
            dsPrepaymentTrans.Clear()
            dsPrepaymentTrans.Dispose()

        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Sub Prepayment_UpdateSTToS(ByVal pPrepaymentID As String)
        Dim dsTemp As New DataSet
        Try
            dsTemp = cls00Connection.getDataSet("select ST from m02Prepayment where PrePaymentID=N'" & cls00Regional.String_Filter(pPrepaymentID) & "'")
            If RowCount(dsTemp) > 0 Then
                If GetDsValue(dsTemp, "ST").ToUpper = "P" Then
                    Dim TotalDebit, TotalCredit As Decimal
                    TotalDebit = 0
                    TotalCredit = 0
                    dsTemp = cls00Connection.getDataSet("select sum(isnull( debit,0)) as TotalDebit,sum(isnull( Credit,0)) as TotalCredit  from  m02PrepaymentTrans where PrePaymentID =N'" & cls00Regional.String_Filter(pPrepaymentID) & "'")
                    If RowCount(dsTemp) > 0 Then
                        TotalDebit = Val(GetDsValue(dsTemp, "TotalDebit"))
                        TotalCredit = Val(GetDsValue(dsTemp, "TotalCredit"))
                    End If
                    If TotalDebit = TotalCredit Then
                        cls00Connection.UpdateData("update m02Prepayment set ST='S' where PrePaymentID=N'" & cls00Regional.String_Filter(pPrepaymentID) & "'")
                    End If
                ElseIf GetDsValue(dsTemp, "ST").ToUpper = "S" Then
                    Dim TotalDebit, TotalCredit As Decimal
                    TotalDebit = 0
                    TotalCredit = 0
                    dsTemp = cls00Connection.getDataSet("select sum(isnull( debit,0)) as TotalDebit,sum(isnull( Credit,0)) as TotalCredit  from  m02PrepaymentTrans where PrePaymentID =N'" & cls00Regional.String_Filter(pPrepaymentID) & "'")
                    If RowCount(dsTemp) > 0 Then
                        TotalDebit = Val(GetDsValue(dsTemp, "TotalDebit"))
                        TotalCredit = Val(GetDsValue(dsTemp, "TotalCredit"))
                    End If
                    If TotalDebit <> TotalCredit Then
                        cls00Connection.UpdateData("update m02Prepayment set ST='P' where PrePaymentID=N'" & cls00Regional.String_Filter(pPrepaymentID) & "'")
                    End If
                End If
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub Prepayment_UpdatePTStatus(ByVal PrePaymentID As String)
        Try
            Dim dsPrepayment As DataSet = cls00Connection.getDataSet("Select * from m02Prepayment where PrepaymentID = '" & cls00Regional.String_Filter(PrePaymentID) & "' ")
            If RowCount(dsPrepayment) <= 0 Then Exit Sub

            Dim dsPrepaymentTrans As DataSet = cls00Connection.getDataSet("Select Sum(Debit) as TotalDebit from m02PrePaymentTrans where PrepaymentID = '" & cls00Regional.String_Filter(PrePaymentID) & "' and  DocType In ('APIN', 'PAYV')")

            If Val(GetDsValue(dsPrepayment, "BaseAmount")) = Val(GetDsValue(dsPrepaymentTrans, "TotalDebit")) Then
                cls00Connection.UpdateData("Update m02Prepayment set PT = 'P' where PrepaymentID = '" & cls00Regional.String_Filter(PrePaymentID) & "' ")
            Else
                cls00Connection.UpdateData("Update m02Prepayment set PT = 'O' where PrepaymentID = '" & cls00Regional.String_Filter(PrePaymentID) & "' ")
            End If
            dsPrepayment.Clear()
            dsPrepayment.Dispose()
            dsPrepaymentTrans.Clear()
            dsPrepaymentTrans.Dispose()
        Catch ex As Exception
            MsgBox("<z02Prepayment.Prepayment_UpdatePTStatus> " & ex.Message)
        End Try
    End Sub

    Public Sub PrePaymentTrans_Insert(ByVal PrePaymentID As String, ByVal DocType As String, ByVal DocRef As String, ByVal DocDate As String, ByVal Debit As Decimal, ByVal Credit As Decimal, ByVal Balance As Decimal, ByVal Description As String, Optional ByVal SubCode As String = "PPMT")
        If PrePaymentID.Trim = "" Then Exit Sub
        Dim dsLength As New DataSet
        Try
            dsLength = pGetTableFields("m02PrepaymentTrans", vpConnStr)
            PrePaymentID = Strings.Left(PrePaymentID, pGetFieldLength(dsLength, "PrePaymentID"))
            DocType = Strings.Left(DocType, pGetFieldLength(dsLength, "DocType"))
            DocRef = Strings.Left(DocRef, pGetFieldLength(dsLength, "DocRef"))
            If IsDate(DocDate) Then
                DocDate = "convert(datetime,'" & CDate(DocDate).ToString("dd/MM/yyyy") & "',103)"
            Else
                DocDate = "null"
            End If
            Description = Strings.Left(Description, pGetFieldLength(dsLength, "Description"))
            Dim EntryStaff As String = Strings.Left(cls00Regional.String_Filter(vpStaffId), pGetFieldLength(dsLength, "EntryStaff"))
            Dim entryDate As String = "convert(datetime,'" & Now.ToString("dd/MM/yyyy HH:mm") & "',103)"
            SubCode = Strings.Left(cls00Regional.String_Filter(SubCode), pGetFieldLength(dsLength, "SubCode"))
            Dim sqlStr As String = "insert into m02PrepaymentTrans(SubCode,PrePaymentID,DocType,DocRef,DocDate,Debit,Credit,Balance,
                                    Description,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate)"
            sqlStr = sqlStr & "values(N'" & SubCode & "',N'" & PrePaymentID & "',N'" & DocType & "',N'" & DocRef & "'," & DocDate & "," & Debit & "," & Credit & "," & Balance & ",
                                    N'" & Description & "',N'" & EntryStaff & "'," & entryDate & ",N'" & EntryStaff & "'," & entryDate & ")"
            cls00Connection.UpdateData(sqlStr)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub PrePayment_CalBalance(ByVal PrePaymentID As String)
        Try
            If PrePaymentID.Trim = "" Then Exit Sub

            Dim TransBal As Decimal = 0
            Dim dsTrans As New DataSet
            dsTrans = cls00Connection.getDataSet("select * from m02PrepaymentTrans where PrePaymentID='" & cls00Regional.String_Filter(PrePaymentID) & "' Order By DocDate, Code")
            For i = 0 To RowCount(dsTrans) - 1
                TransBal += Val(GetDsValue(dsTrans, "Debit", i)) - Val(GetDsValue(dsTrans, "Credit", i))
                cls00Connection.UpdateData("update m02PrepaymentTrans set Balance=" & TransBal & " where code=" & Val(GetDsValue(dsTrans, "Code", i)))
            Next
            dsTrans.Clear()
            dsTrans.Dispose()

            Dim dsTransCountJrnv As New DataSet
            dsTransCountJrnv = cls00Connection.getDataSet("select Count(*) as JrnvNo from m02PrepaymentTrans where PrePaymentID='" & cls00Regional.String_Filter(PrePaymentID) & "' and DocType = 'JRNV'")
            Dim JrnvNo As Decimal = Val(GetDsValue(dsTransCountJrnv, "JrnvNo"))
            dsTransCountJrnv.Clear()
            dsTransCountJrnv.Dispose()

            Dim balance As Decimal = 0
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select sum(isnull(Debit,0)-isnull(Credit,0))  as balance from m02PrepaymentTrans where PrePaymentID=N'" & cls00Regional.String_Filter(PrePaymentID) & "'")
            If RowCount(dsTemp) > 0 Then balance = Val(GetDsValue(dsTemp, "balance"))
            dsTemp.Dispose()
            cls00Connection.UpdateData("update m02PrePayment set balance=" & balance & ", NoOfMonth=" & JrnvNo & " where PrePaymentID=N'" & cls00Regional.String_Filter(PrePaymentID) & "'")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m02Prepayment_pGenerateJournalVoucherHeader(ByRef pVoucherNumber As String, ByVal pDocDate As String, ByVal pComments As String)
        Dim docDate As Date
        If IsDate(pDocDate) Then
            docDate = CDate(pDocDate)
        Else
            docDate = Now
        End If

        Dim calendarPeriod As String = cls00Regional.Period_Calendar(docDate)
        Dim glPeriod As String = cls00Regional.Period_Accounting(calendarPeriod)
        pVoucherNumber = cls00DocControl.DocControl_Add("JV", vppDocWidthJrnv, calendarPeriod)

        Dim intSqlCode As Integer = cls02Jrnv.InitSqlCode("m02Jrnv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)

        If DBSetNull2Zero("m02Jrnv", "CODE", intSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim strSql As String = "UPDATE m02Jrnv set " & _
                                    " VoucherNumber =@txtVoucherNumber, " & _
                                    " CalendarPeriod=@txtCalendarPeriod ," & _
                                    " GlPeriod=@txtGlPeriod, " & _
                                    " PostStatus=@txtPostStatus, " & _
                                    " GlStatus=@txtGlStatus," & _
                                    " JournalDate=@mskJournalDate," & _
                                    " DebitBase=@txtDebitBase," & _
                                    " DebitOriginal=@vDebitOriginal," & _
                                    " CreditBase=@txtCreditBase," & _
                                    " CreditOriginal=@vCreditOriginal," & _
                                    " DifferenceBase=@txtDifferenceBase," & _
                                    " Comments=@txtComments, " & _
                                    " Source=@txtSource, " & _
                                    " SourceRef=@txtSourceRef, " & _
                                    " StaffId=@txtStaffId, " & _
                                    " EntryDate=@txtEntryDate , " & _
                                    " LastAddEditStaff=@txtLastAddEditStaff, " & _
                                    " LastAddEdit=@txtLastAddEdit, " & _
                                    " Branch=@vBranch " & _
                                    " WHERE CODE =@CODE "

        Try
            'Establish Connection
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02Jrnv", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCalendarPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPostStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@mskJournalDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtDebitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDebitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCreditBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vCreditOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDifferenceBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSource", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSourceRef", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtStaffId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vBranch", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))

            ' Set Parameter Values

            cmdSql.Parameters("@txtVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtCalendarPeriod").Value = Strings.Left(calendarPeriod, pGetFieldLength(dsFieldLength, "CalendarPeriod"))
            cmdSql.Parameters("@txtPostStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "PostStatus"))
            cmdSql.Parameters("@txtGlStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "GlStatus"))
            cmdSql.Parameters("@mskJournalDate").Value = docDate
            cmdSql.Parameters("@txtGlPeriod").Value = Strings.Left(glPeriod, pGetFieldLength(dsFieldLength, "GlPeriod"))
            cmdSql.Parameters("@txtDebitBase").Value = 0
            cmdSql.Parameters("@txtCreditBase").Value = 0
            cmdSql.Parameters("@txtDifferenceBase").Value = 0
            cmdSql.Parameters("@vDebitOriginal").Value = 0
            cmdSql.Parameters("@vCreditOriginal").Value = 0
            cmdSql.Parameters("@txtComments").Value = Strings.Left(pComments, pGetFieldLength(dsFieldLength, "Comments"))
            cmdSql.Parameters("@txtStaffId").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "StaffId"))
            cmdSql.Parameters("@txtSource").Value = ""
            cmdSql.Parameters("@txtSourceRef").Value = ""
            cmdSql.Parameters("@txtEntryDate").Value = Now
            cmdSql.Parameters("@txtLastAddEditStaff").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
            cmdSql.Parameters("@txtLastAddEdit").Value = Now
            cmdSql.Parameters("@vBranch").Value = Strings.Left(cls00Regional.Nothing_toString(cls03Staff.Staff_getBranch(vpStaffId)), pGetFieldLength(dsFieldLength, "Branch"))
            cmdSql.Parameters("@code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()

            Call cls00Common.pProcessNullFields("m02Jrnv", vpConnStr, "code=" & intSqlCode)
        Catch ex As Exception
            MsgBox("<f05MassGenAmortizationJournal.pGenerateJournalVoucherHeader> " & ex.Message)
        End Try
    End Sub


End Class
