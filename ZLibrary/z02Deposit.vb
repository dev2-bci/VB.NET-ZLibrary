Option Explicit On
Imports System.Data.SqlClient
Imports ZSelection
Imports System.Windows.Forms

Imports mdl02Account

Public Class z02Deposit

    Public Function m02DepositTransDate_isGreater(ByVal pModule As String, ByVal pVoucherNumber As String) As String
        m02DepositTransDate_isGreater = ""
        Try
            Dim tableDet As String = ""
            Dim table As String = ""
            Dim vDate As String = ""
            Select Case pModule.ToUpper
                Case "RECV"
                    table = "m02Recv"
                    tableDet = "m02RecvDet"
                    vDate = "ReceiptDate"
                Case "PAYV"
                    table = "m02Payv"
                    tableDet = "m02PayvDet"
                    vDate = "PaymentDate"
                Case "APIN"
                    table = "m02Payable"
                    tableDet = "m02PayableDet"
                    vDate = "SalesDate"
                Case "ARIN"
                    table = "m02Sales"
                    tableDet = "m02SalesDet"
                    vDate = "SalesDate"
            End Select


            Dim sqlString As String = "Select Top 1 Reftype  From " & tableDet & " A inner Join " & table & " B  on
                                        A.VoucherNUmber = B.VoucherNUmber 
                                        Inner join
                                        (Select MAX(transDate) TransDate , DepositNo From m02DepositTrans  WHERE POSTSTATUS = 'P'   Group By DepositNo )  as C
                                        on A.Reftype = C.DepositNo where (  A.SubCode = 'DEPO' or A.SubCode = 'DEPU' ) 
                                        and C.TransDate > B." & vDate & " and A.VoucherNumber = '" & pVoucherNumber & "'"

            Using ds = cls00Connection.getDataSet(sqlString)
                If RowCount(ds) > 0 Then
                    m02DepositTransDate_isGreater = GetDsValue(ds, "Reftype")

                End If
            End Using

        Catch ex As Exception
            Throw ex
        End Try
    End Function


    Public Sub m02DepositTrans_DEPO_Update(ByVal pAction As String, ByVal pDepositNo As String, ByVal pModuleX As String, ByVal pDoc_No As String, ByVal pDocDate As String, ByVal pDesc As String, ByVal pCreditBase As Decimal, ByVal pCreditOriginal As Decimal, ByVal pDebitBase As Decimal, ByVal pDebitOriginal As Decimal, ByVal pCurrency As String, ByVal pCode As Decimal, Optional ByVal pRefType As String = "", Optional ByVal pPostStatus As String = "P")
        Try
            Dim tableDet As String = ""
            Dim subCode = "SubCode"
            Select Case pModuleX.ToUpper
                Case "RECV"
                    tableDet = "m02RecvDet"
                Case "PAYV"
                    tableDet = "m02PayvDet"
                Case "APIN"
                    tableDet = "m02PayableDet"
                Case "ARIN"
                    tableDet = "m02SalesDet"
                Case "JRNV"
                    tableDet = "m02JrnvDet"
                    subCode = "Sub"
            End Select

            If pAction = "U" Then
                Dim dsDeposit As DataSet = cls00Connection.getDataSet("select * from m02Deposit where DepositNo='" & cls00Regional.String_Filter(pDepositNo) & "'")
                If RowCount(dsDeposit) <= 0 Then Exit Sub
                Dim sqlCode As Decimal = cls00Common.InitSqlCode("m02DepositTrans", "DepositNo", "EntryStaff", vpStaffId, vpConnStr)

                Dim exrate As Double = 1


                If tableDet <> "" Then
                    Using dsexrate = cls00Connection.getDataSet("Select * from " & tableDet & " where VoucherNumber = '" & pDoc_No & "' and reftype = '" & pDepositNo & "' ")
                        If RowCount(dsexrate) > 0 Then
                            exrate = Format2Value(GetDsValue(dsexrate, "ExchangeRate"))
                        End If
                    End Using
                End If

                Dim strSql As String = "UPDATE m02DepositTrans SET " &
                                " Exrate=@Exrate , " &
                                " ExGl=@ExGl ," &
                                " ModuleX=@txtModuleX , " &
                                " RefType=@txtRefType , " &
                                " DepositNo=@txtDepositNo , " &
                                " TransRef=@txtTransRef , " &
                                " TransDate=@mskTransDate , " &
                                " TransDesc=@txtTransDesc , " &
                                " DocType='DEPO' , " &
                                " CreditBase=@txtCreditBase , " &
                                " CreditOriginal=@txtCreditOriginal , " &
                                " DebitBase=@txtDebitBase , " &
                                " DebitOriginal=@txtDebitOriginal , " &
                                " BalanceBase=@txtBalanceBase , " &
                                " BalanceOriginal=@txtBalanceOriginal , " &
                                " GlStatus='O' , " &
                                " PostStatus=@txtPostStatus , " &
                                " Currency=@txtCurrency , " &
                                " RefSQLID=@txtRefSQLID , " &
                                " SourceSqlCode=@txtSourceSqlCode , " &
                                " StaffID=@txtStaffID , " &
                                " EntryStaff=@txtEntryStaff , " &
                                " EntryDate=@mskEntryDate , " &
                                " LastAddEditStaff=@txtLastAddEditStaff , " &
                                " LastAddEditDate=@mskLastAddEditDate  " &
                                " WHERE Code =@Code "

                'Establish Connection
                Dim conn As New SqlConnection(vpConnStr)
                conn.Open()

                ' Create SQL Command
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                Dim dsLength As New DataSet
                dsLength = pGetTableFields("m02DepositTrans", vpConnStr)

                cmdSql.Parameters.Add(New SqlParameter("@Exrate", SqlDbType.Decimal)).Value = exrate
                cmdSql.Parameters.Add(New SqlParameter("@ExGl", SqlDbType.Decimal)).Value = 0

                cmdSql.Parameters.Add(New SqlParameter("@txtModuleX", SqlDbType.NVarChar)).Value = Strings.Left(pModuleX, pGetFieldLength(dsLength, "ModuleX"))
                cmdSql.Parameters.Add(New SqlParameter("@txtRefType", SqlDbType.NVarChar)).Value = Strings.Left(pRefType, pGetFieldLength(dsLength, "RefType"))
                cmdSql.Parameters.Add(New SqlParameter("@txtDepositNo", SqlDbType.NVarChar)).Value = Strings.Left(pDepositNo, pGetFieldLength(dsLength, "DepositNo"))
                cmdSql.Parameters.Add(New SqlParameter("@txtTransRef", SqlDbType.NVarChar)).Value = Strings.Left(pDoc_No, pGetFieldLength(dsLength, "TransRef"))

                If IsDate(pDocDate) Then
                    cmdSql.Parameters.Add(New SqlParameter("@mskTransDate", SqlDbType.DateTime)).Value = CDate(pDocDate)
                Else
                    cmdSql.Parameters.Add(New SqlParameter("@mskTransDate", SqlDbType.DateTime)).Value = DBNull.Value
                End If
                cmdSql.Parameters.Add(New SqlParameter("@txtTransDesc", SqlDbType.NVarChar)).Value = Strings.Left(pDesc, pGetFieldLength(dsLength, "TransDesc"))

                cmdSql.Parameters.Add(New SqlParameter("@txtPostStatus", SqlDbType.NVarChar)).Value = Strings.Left(pPostStatus, pGetFieldLength(dsLength, "PostStatus"))
                cmdSql.Parameters.Add(New SqlParameter("@txtCreditBase", SqlDbType.Decimal)).Value = Val(pCreditBase)
                cmdSql.Parameters.Add(New SqlParameter("@txtCreditOriginal", SqlDbType.Decimal)).Value = Val(pCreditOriginal)
                cmdSql.Parameters.Add(New SqlParameter("@txtDebitBase", SqlDbType.Decimal)).Value = Val(pDebitBase)
                cmdSql.Parameters.Add(New SqlParameter("@txtDebitOriginal", SqlDbType.Decimal)).Value = Val(pDebitOriginal)
                cmdSql.Parameters.Add(New SqlParameter("@txtBalanceBase", SqlDbType.Decimal)).Value = 0
                cmdSql.Parameters.Add(New SqlParameter("@txtBalanceOriginal", SqlDbType.Decimal)).Value = 0
                cmdSql.Parameters.Add(New SqlParameter("@txtCurrency", SqlDbType.NVarChar)).Value = Strings.Left(pCurrency, pGetFieldLength(dsLength, "Currency"))

                cmdSql.Parameters.Add(New SqlParameter("@txtSourceSqlCode", SqlDbType.Decimal)).Value = Val(pCode)
                cmdSql.Parameters.Add(New SqlParameter("@txtRefSQLID", SqlDbType.Decimal)).Value = Val(GetDsValue(dsDeposit, "Code"))

                cmdSql.Parameters.Add(New SqlParameter("@txtStaffID", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsLength, "StaffID"))
                cmdSql.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsLength, "EntryStaff"))
                cmdSql.Parameters.Add(New SqlParameter("@mskEntryDate", SqlDbType.DateTime)).Value = Now
                cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsLength, "LastAddEditStaff"))
                cmdSql.Parameters.Add(New SqlParameter("@mskLastAddEditDate", SqlDbType.DateTime)).Value = Now
                cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = sqlCode

                cmdSql.ExecuteNonQuery()

                ' Close Connection 
                If (conn.State = ConnectionState.Open) Then
                    conn.Close()
                End If

                dsDeposit.Clear()
                dsDeposit.Dispose()

                Call m02DepositTrans_CalculateExRate(pDepositNo)

            ElseIf pAction = "R" Then
                Dim sqlUpdate = "delete from m02DepositTrans where ModuleX='" & cls00Regional.String_Filter(pModuleX) & "' and TransRef='" & pDoc_No & "' And DepositNo='" & pDepositNo & "';"
                sqlUpdate = sqlUpdate & " Delete From  " & tableDet & " where reftype = '" & pDepositNo & "' and VoucherNumber = '" & pDoc_No & "' and " & subCode & " = 'DIST' "
                cls00Connection.UpdateData(sqlUpdate)
            End If

            Call m02DepositTrans_CalculateAmountByTrans(pDepositNo)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m02DepositTrans_CalculateExRate(ByVal pDepositNo As String)
        Try
            'pDepositNo = cls00Regional.String_Filter(pDepositNo)

            m02DepositTrans_CalculateAmountByTrans(pDepositNo)
            'Using dsDepoTrans = cls00Connection.getDataSet("Select Top 1 * From m02DepositTrans where DepositNo ='" & pDepositNo & "'   order by code desc")
            '    If RowCount(dsDepoTrans) > 0 Then
            '        Dim exrate As Double = Format2Value(GetDsValue(dsDepoTrans, "exrate"))
            '        If exrate = 1 Or exrate = 0 Then Exit Sub

            '        Dim table As String = "", tableDet As String = ""
            '        Dim ledgerCode As String = "", subledgerCode As String = "", ledgername As String = ""
            '        Dim vouhcerNumber As String = GetDsValue(dsDepoTrans, "TransRef")


            '        Dim balorig As Double = Format2Value(GetDsValue(dsDepoTrans, "BalanceOriginal"))
            '        Dim balbase As Double = Format2Value(GetDsValue(dsDepoTrans, "BalanceBase"))

            '        Using dsexgl = cls00Connection.getDataSet("Select SUM(exgl ) exgl From m02DepositTrans where DepositNo = '" & pDepositNo & "' ")
            '            Dim exgl As Double = Format2Value(GetDsValue(dsexgl, "exgl"))
            '            balbase = balbase - exgl
            '        End Using


            '        Dim gainloss As Double = 0

            '        Select Case GetDsValue(dsDepoTrans, "ModuleX").ToUpper
            '            Case "RECV"
            '                table = "m02Recv"
            '                tableDet = "m02RecvDet"
            '            Case "PAYV"
            '                table = "m02Payv"
            '                tableDet = "m02PayvDet"
            '            Case "APIN"
            '                table = "m02Payable"
            '                tableDet = "m02PayableDet"
            '            Case "ARIN"
            '                table = "m02Sales"
            '                tableDet = "m02SalesDet"
            '        End Select

            '        If table = "" Then Exit Sub


            '        Using dsLedger = cls00Connection.getDataSet("Select * From " & tableDet & " where VoucherNumber ='" & vouhcerNumber & "' and RefType = '" & pDepositNo & "'")
            '            If RowCount(dsLedger) > 0 Then
            '                ledgerCode = GetDsValue(dsLedger, "LedgerCode")
            '                subledgerCode = GetDsValue(dsLedger, "SubLedgerCode")
            '                ledgername = GetDsValue(dsLedger, "LedgerName")
            '            End If
            '        End Using

            '        gainloss = balbase - (Format2Num((balorig * exrate), 2))

            '        If gainloss <> 0 Then
            '            cls00Connection.UpdateData(" Update m02DepositTrans Set  ExGl = " & gainloss &
            '                                       " where code=" & GetDsValue(dsDepoTrans, "Code") & "")

            '            'cls00Connection.UpdateData(" Update m02DepositTrans Set BalanceBase= BalanceBase + " & IIf(gainloss < 0, gainloss * -1, gainloss) & ",  ExGl = " & gainloss &
            '            '                           " where code=" & GetDsValue(dsDepoTrans, "Code") & "")
            '            Dim intSqlCode As Integer = 0
            '            Select Case GetDsValue(dsDepoTrans, "ModuleX").ToUpper
            '                Case "RECV"

            '                    ''For Depo ledger
            '                    intSqlCode = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '                    Dim recvdet As New mdl02RecvDet(intSqlCode)
            '                    recvdet.Create(vouhcerNumber, "DIST", vpStaffId, ledgerCode, subledgerCode)
            '                    recvdet.Gst = "EX"
            '                    recvdet.GstRate = 0
            '                    recvdet.VoucherNumber = vouhcerNumber
            '                    recvdet.RefType = pDepositNo
            '                    recvdet.LedgerName = ledgername
            '                    recvdet.Currency = vppCurrBase

            '                    recvdet.UnitOriginal = gainloss * -1
            '                    recvdet.UnitBase = gainloss * -1
            '                    recvdet.ValueOriginal = gainloss * -1
            '                    recvdet.ValueBase = gainloss * -1
            '                    recvdet.AppliedOriginal = gainloss * -1
            '                    recvdet.AppliedBase = gainloss * -1

            '                    recvdet.Description = "Exchange Gain Loss for Depo: " & pDepositNo & ""
            '                    recvdet.Save(vpConnStr)


            '                    ''For Gain  Loss ledger
            '                    intSqlCode = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '                    recvdet = New mdl02RecvDet(intSqlCode)
            '                    recvdet.Create(vouhcerNumber, "DIST", vpStaffId, vppLedgerExAr, vppSubLedgerExAr)

            '                    recvdet.Gst = "EX"
            '                    recvdet.GstRate = 0
            '                    recvdet.VoucherNumber = vouhcerNumber
            '                    recvdet.RefType = pDepositNo
            '                    recvdet.LedgerName = ""
            '                    recvdet.Currency = vppCurrBase

            '                    recvdet.UnitOriginal = gainloss
            '                    recvdet.UnitBase = gainloss
            '                    recvdet.ValueOriginal = gainloss
            '                    recvdet.ValueBase = gainloss
            '                    recvdet.AppliedOriginal = gainloss
            '                    recvdet.AppliedBase = gainloss

            '                    recvdet.Description = "Exchange Gain Loss for Depo: " & pDepositNo & ""
            '                    recvdet.Save(vpConnStr)


            '                Case "PAYV"

            '                    intSqlCode = cls02Sales.InitSqlCode("m02PayvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '                    Dim payvDet As New mdl02PayvDet(intSqlCode)
            '                    payvDet.Create(vouhcerNumber, "DIST", vpStaffId, ledgerCode, subledgerCode)
            '                    payvDet.Gst = "EX"
            '                    payvDet.GstRate = 0
            '                    payvDet.VoucherNumber = vouhcerNumber
            '                    payvDet.RefType = pDepositNo
            '                    payvDet.LedgerName = ledgername
            '                    payvDet.Currency = vppCurrBase
            '                    payvDet.UnitOriginal = gainloss
            '                    payvDet.UnitBase = gainloss
            '                    payvDet.ValueOriginal = gainloss
            '                    payvDet.ValueBase = gainloss
            '                    payvDet.AppliedOriginal = gainloss
            '                    payvDet.AppliedBase = gainloss
            '                    payvDet.Description = "Exchange Gain Loss for Depo: " & pDepositNo & ""
            '                    payvDet.Save(vpConnStr)

            '                    ''For Gain  Loss ledger
            '                    intSqlCode = cls02Recv.InitSqlCode("m02PayvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '                    payvDet = New mdl02PayvDet(intSqlCode)
            '                    payvDet.Create(vouhcerNumber, "DIST", vpStaffId, vppLedgerExAr, vppSubLedgerExAr)

            '                    payvDet.Gst = "EX"
            '                    payvDet.GstRate = 0
            '                    payvDet.VoucherNumber = vouhcerNumber
            '                    payvDet.RefType = pDepositNo
            '                    payvDet.LedgerName = ""
            '                    payvDet.Currency = vppCurrBase
            '                    payvDet.UnitOriginal = gainloss * -1
            '                    payvDet.UnitBase = gainloss * -1
            '                    payvDet.ValueOriginal = gainloss * -1
            '                    payvDet.ValueBase = gainloss * -1
            '                    payvDet.AppliedOriginal = gainloss * -1
            '                    payvDet.AppliedBase = gainloss * -1
            '                    payvDet.Description = "Exchange Gain Loss for Depo: " & pDepositNo & ""
            '                    payvDet.Save(vpConnStr)



            '                Case "APIN"
            '                    intSqlCode = cls02Sales.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '                    Dim payableDet As New mdl02PayableDet(intSqlCode)
            '                    payableDet.Create(vouhcerNumber, "DIST", vpStaffId, )
            '                    payableDet.LedgerCode = ledgerCode
            '                    payableDet.SubLedgerCode = subledgerCode
            '                    payableDet.LedgerName = ledgername
            '                    payableDet.Gst = "EX"
            '                    payableDet.GstRate = 0
            '                    payableDet.VoucherNumber = vouhcerNumber
            '                    payableDet.RefType = pDepositNo
            '                    payableDet.Currency = vppCurrBase
            '                    payableDet.UnitOriginal = gainloss
            '                    payableDet.UnitBase = gainloss
            '                    payableDet.ValueOriginal = gainloss
            '                    payableDet.ValueBase = gainloss
            '                    payableDet.TaxBase = payableDet.ValueBase
            '                    payableDet.AppliedOriginal = gainloss
            '                    payableDet.AppliedBase = gainloss
            '                    payableDet.Description = "Exchange Gain Loss for Depo: " & pDepositNo & ""
            '                    payableDet.Save(vpConnStr)



            '                    ''For Gain  Loss ledger
            '                    intSqlCode = cls02Recv.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '                    payableDet = New mdl02PayableDet(intSqlCode)
            '                    payableDet.Create(vouhcerNumber, "DIST", vpStaffId)

            '                    payableDet.LedgerCode = vppLedgerExAp
            '                    payableDet.SubLedgerCode = vppSubLedgerExAp
            '                    payableDet.LedgerName = ""
            '                    payableDet.Gst = "EX"
            '                    payableDet.GstRate = 1
            '                    payableDet.VoucherNumber = vouhcerNumber
            '                    payableDet.RefType = pDepositNo
            '                    payableDet.Currency = vppCurrBase
            '                    payableDet.UnitOriginal = gainloss * -1
            '                    payableDet.UnitBase = gainloss * -1
            '                    payableDet.ValueOriginal = gainloss * -1
            '                    payableDet.ValueBase = gainloss * -1
            '                    payableDet.TaxBase = payableDet.ValueBase
            '                    payableDet.AppliedOriginal = gainloss * -1
            '                    payableDet.AppliedBase = gainloss * -1
            '                    payableDet.Description = "Exchange Gain Loss for Depo: " & pDepositNo & ""
            '                    payableDet.Save(vpConnStr)



            '                Case "ARIN"

            '                    intSqlCode = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '                    Dim salesDet As New mdl02SalesDet(intSqlCode)
            '                    salesDet.Create(vouhcerNumber, "DIST", vpStaffId)

            '                    salesDet.VoucherNumber = vouhcerNumber
            '                    salesDet.RefType = pDepositNo
            '                    salesDet.LedgerCode = ledgerCode
            '                    salesDet.SubLedgerCode = subledgerCode
            '                    salesDet.LedgerName = ledgername
            '                    salesDet.Gst = "EX"
            '                    salesDet.GstRate = 1
            '                    salesDet.Currency = vppCurrBase
            '                    salesDet.UnitOriginal = gainloss * -1
            '                    salesDet.UnitBase = gainloss * -1
            '                    salesDet.ValueOriginal = gainloss * -1
            '                    salesDet.ValueBase = gainloss * -1
            '                    salesDet.AppliedOriginal = gainloss * -1
            '                    salesDet.AppliedBase = gainloss * -1
            '                    salesDet.TaxBase = salesDet.ValueBase
            '                    salesDet.Description = "Exchange Gain Loss for Depo: " & pDepositNo & ""
            '                    salesDet.URCST = "C"
            '                    salesDet.Save(vpConnStr)



            '                    ''For Gain  Loss ledger
            '                    intSqlCode = cls02Recv.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '                    salesDet = New mdl02SalesDet(intSqlCode)
            '                    salesDet.Create(vouhcerNumber, "DIST", vpStaffId)

            '                    salesDet.LedgerCode = vppLedgerExAr
            '                    salesDet.SubLedgerCode = vppSubLedgerExAr
            '                    salesDet.LedgerName = ""
            '                    salesDet.Gst = "EX"
            '                    salesDet.GstRate = 0
            '                    salesDet.VoucherNumber = vouhcerNumber
            '                    salesDet.RefType = pDepositNo
            '                    salesDet.Currency = vppCurrBase
            '                    salesDet.UnitOriginal = gainloss
            '                    salesDet.UnitBase = gainloss
            '                    salesDet.ValueOriginal = gainloss
            '                    salesDet.ValueBase = gainloss
            '                    salesDet.AppliedOriginal = gainloss
            '                    salesDet.AppliedBase = gainloss
            '                    salesDet.TaxBase = salesDet.ValueBase
            '                    salesDet.Description = "Exchange Gain Loss for Depo: " & pDepositNo & ""
            '                    salesDet.URCST = "C"
            '                    salesDet.Save(vpConnStr)

            '            End Select

            '        End If

            '    End If
            'End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Sub



    Public Sub m02DepositTrans_CalculateAmountByTrans(ByVal pDepositNo As String)
        Try

            pDepositNo = cls00Regional.String_Filter(pDepositNo)
            cls00Connection.UpdateData("update m02Deposit Set TransOriginal=0, TransBase = 0 where DepositNo='" & cls00Regional.String_Filter(pDepositNo) & "'")

            Dim dsDepositTrans As DataSet = cls00Connection.getDataSet("select Sum(isNull(DebitOriginal, 0)-isNull(CreditOriginal, 0)) As 
                                            TransOriginal, Sum(isNull(DebitBase, 0)-isNull(CreditBase, 0)) As TransBase From m02DepositTrans 
                                            where DepositNo='" & cls00Regional.String_Filter(pDepositNo) & "' AND POSTSTATUS = 'P' ")

            If RowCount(dsDepositTrans) > 0 Then
                cls00Connection.UpdateData("update m02Deposit Set TransOriginal=" & Val(GetDsValue(dsDepositTrans, "TransOriginal")) & ", 
                                            TransBase=" & Val(GetDsValue(dsDepositTrans, "TransBase")) & ", LedgerOriginal=OpenOriginal+" & Val(GetDsValue(dsDepositTrans, "TransOriginal")) & ", 
                                            LedgerBase=OpenBase+" & Val(GetDsValue(dsDepositTrans, "TransBase")) & " where DepositNo='" & cls00Regional.String_Filter(pDepositNo) & "'")
            End If

            Dim vOpenOriginal As Decimal = 0, vOpenBase As Decimal = 0, decHireDepoBal As Decimal = 0
            Dim dsDeposit As DataSet = cls00Connection.getDataSet("select * from m02Deposit where DepositNo='" & cls00Regional.String_Filter(pDepositNo) & "'")
            If RowCount(dsDeposit) > 0 Then
                vOpenOriginal = Val(GetDsValue(dsDeposit, "OpenOriginal"))
                vOpenBase = Val(GetDsValue(dsDeposit, "OpenBase"))
                decHireDepoBal = vOpenBase
            End If

            dsDepositTrans = cls00Connection.getDataSet("select * from m02DepositTrans where DepositNo='" & cls00Regional.String_Filter(pDepositNo) & "'
                                                         AND POSTSTATUS = 'P'  Order By TransDate, Code")
            For i = 0 To RowCount(dsDepositTrans) - 1
                vOpenOriginal += Val(GetDsValue(dsDepositTrans, "DebitOriginal", i)) - Val(GetDsValue(dsDepositTrans, "CreditOriginal", i))
                vOpenBase += Val(GetDsValue(dsDepositTrans, "DebitBase", i)) - Val(GetDsValue(dsDepositTrans, "CreditBase", i))
                cls00Connection.UpdateData("update m02DepositTrans set BalanceOriginal=" & vOpenOriginal & ", BalanceBase=" & vOpenBase & " 
                                            where code=" & Val(GetDsValue(dsDepositTrans, "Code", i)))
            Next

            If vpMod2136 Then  'update rental deposit balance
                Dim DepositBalance As Decimal = 0

                Using dsDepositTotal = cls00Connection.getDataSet("Select * From m02Deposit where DocRef = '" & cls00Regional.String_Filter(GetDsValue(dsDeposit, "DocRef")) & "'")
                    If RowCount(dsDepositTotal) > 0 Then
                        For i = 0 To RowCount(dsDepositTotal) - 1
                            Using dsBalance = cls00Connection.getDataSet("select top 1 BalanceBase from m02DepositTrans 
                                                                          where DepositNo='" & GetDsValue(dsDepositTotal, "DepositNo", i) &
                                                                         "'  AND POSTSTATUS = 'P'  Order By TransDate desc , Code desc")
                                If RowCount(dsDepositTrans) > 0 Then
                                    DepositBalance = DepositBalance + (-1 * Val(GetDsValue(dsBalance, "BalanceBase")))
                                Else
                                    DepositBalance = decHireDepoBal * -1
                                End If
                            End Using
                        Next
                        cls00Connection.UpdateData("update m21Hire set DepositBalance=" & DepositBalance & "  where HireAgmt=N'" &
                                                    cls00Regional.String_Filter(GetDsValue(dsDeposit, "DocRef")) & "'")

                    End If
                End Using


            End If

            dsDeposit.Clear()
            dsDeposit.Dispose()

            dsDepositTrans.Clear()
            dsDepositTrans.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function m02Deposit_Exists(ByVal pDepositNo As String) As Boolean
        m02Deposit_Exists = False
        Dim dsDeposit As DataSet = cls00Connection.getDataSet("select * from m02Deposit where DepositNo='" & cls00Regional.String_Filter(pDepositNo) & "'")
        If RowCount(dsDeposit) > 0 Then m02Deposit_Exists = True

        dsDeposit.Clear()
        dsDeposit.Dispose()
    End Function

    Public Sub m02Deposit_UpdateGLStatus(ByVal pVoucherNumber As String, ByVal pModuleX As String, ByVal pGlStatus As String)
        cls00Connection.UpdateData("update m02DepositTrans Set GlStatus='" & cls00Regional.String_Filter(pGlStatus) & "' where TransRef='" & cls00Regional.String_Filter(pVoucherNumber) & "' And ModuleX='" & cls00Regional.String_Filter(pModuleX) & "'")
    End Sub

    Public Sub m02Deposit_ReceiptAutoGenCreditNote(ByVal pAction As String, ByVal pRecvDetCode As Decimal)
        If Not vppShowDepositOnStatement Then Exit Sub

        Dim ds02Recv As DataSet = cls00Connection.getDataSet("SELECT A.VoucherNumber, A.ReceiptDate, A.CalendarPeriod, A.ChequeCurrency, C.ContactType, C.CustCode, C.CustName, B.* " &
                                     "FROM m02Recv A INNER JOIN m02RecvDet B ON A.VoucherNumber=B.VoucherNumber " &
                                     "INNER JOIN m02Deposit C ON B.RefType=C.DepositNo " &
                                     "WHERE B.CODE=" & pRecvDetCode)

        If RowCount(ds02Recv) > 0 Then
            If pAction = "U" Then
                Dim VoucherNumber As String = pGenDepositCreditNoteHeader(ds02Recv)
                Call pGenDepositCreditNoteDetail(VoucherNumber, ds02Recv)

                Call cls02Sales.UpdateHeaderBASE_GST(VoucherNumber)
                Call cls02GL.UpdateHeader(VoucherNumber, "ARIN")
                Call Global.Z02Sales.M02SALES_UPDATE(cls00Common.pGetSqlCode("m02Sales", "VoucherNumber", VoucherNumber, vpConnStr), False)
            Else
                Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT CODE FROM m02Sales WHERE Source='DEPO' And SourceRef='" & cls00Regional.String_Filter(GetDsValue(ds02Recv, "VoucherNumber")) & "' And SourceSQLID=" & Val(GetDsValue(ds02Recv, "CODE")))
                If RowCount(ds02Sales) > 0 Then
                    Call Global.Z02Sales.M02SALES_REVERSE(Val(GetDsValue(ds02Sales, "CODE")), False)
                    cls00Connection.UpdateData("UPDATE m02Sales SET PostStatus='V' WHERE CODE=" & Val(GetDsValue(ds02Sales, "CODE")))
                End If

                ds02Sales.Clear()
                ds02Sales.Dispose()
            End If
        End If

        ds02Recv.Clear()
        ds02Recv.Dispose()

    End Sub

    Private Function pGenDepositCreditNoteHeader(ByVal pDs02Recv As DataSet) As String
        pGenDepositCreditNoteHeader = ""

        Dim VoucherNumber As String = "", CalendarPeriod As String = "", pDocPrefix As String = vppCreditNotePrefix, pDocType As String = "ARCN"
        Dim salesDate As Date = Now
        If IsDate(GetDsValue(pDs02Recv, "ReceiptDate")) Then salesDate = CDate(GetDsValue(pDs02Recv, "ReceiptDate"))
        Dim DocPrefix, GlPeriod, ContactType, CustCode, CustName, Currency, CustBranchCode, Comments, CustAttention, DeliveryContactNo, StaffCode As String
        Dim CustAddBlock, CustAddNos, CustAddFloor, CustAddUnit, CustAddBuilding, CustAddress1, CustAddStreet, CustAddPostal, CustAddCity, CustAddState, CustAddCountry, CustTelephone, CustFax, LedgerCode, SubLedgerCode As String
        Dim Source As String = "", SourceRef As String = "", SourceSQLID As Decimal = 0
        Dim ReferenceOUR As String = ""
        Dim Terms As String = "", TermsDay As Decimal = 0
        Dim dsLength As New DataSet
        Dim intSqlCode As Integer = 0
        Dim ExchangeRate As Decimal = 0

        dsLength = pGetTableFields("m02Sales", vpConnStr)
        DocPrefix = Strings.Left(cls00Regional.String_Filter(pDocPrefix), pGetFieldLength(dsLength, "DocPrefix"))

        CalendarPeriod = GetDsValue(pDs02Recv, "CalendarPeriod")
        GlPeriod = ""
        If CalendarPeriod <> "" Then GlPeriod = cls00Regional.Period_Accounting(CalendarPeriod)

        CalendarPeriod = Strings.Left(cls00Regional.String_Filter(CalendarPeriod), pGetFieldLength(dsLength, "CalendarPeriod"))
        GlPeriod = Strings.Left(cls00Regional.String_Filter(GlPeriod), pGetFieldLength(dsLength, "GlPeriod"))

        Source = "DEPO"
        SourceRef = GetDsValue(pDs02Recv, "VoucherNumber")
        SourceSQLID = Val(GetDsValue(pDs02Recv, "CODE"))

        ReferenceOUR = GetDsValue(pDs02Recv, "RefType")

        Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT VoucherNumber, CODE FROM m02Sales WHERE Source='" & Source & "' And SourceRef='" & cls00Regional.String_Filter(SourceRef) & "' And SourceSQLID=" & SourceSQLID)
        If RowCount(ds02Sales) > 0 Then
            intSqlCode = Val(GetDsValue(ds02Sales, "CODE"))
            VoucherNumber = GetDsValue(ds02Sales, "VoucherNumber")
            cls00Connection.UpdateData("DELETE FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "'")
        Else
            intSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            VoucherNumber = cls00DocControl.DocControl_Add(vppCreditNotePrefix, vppDocWidthArin, GetDsValue(pDs02Recv, "CalendarPeriod"))
        End If

        ds02Sales.Clear()
        ds02Sales.Dispose()

        ContactType = GetDsValue(pDs02Recv, "ContactType")
        CustCode = GetDsValue(pDs02Recv, "CustCode")
        CustName = GetDsValue(pDs02Recv, "CustName")

        Currency = GetDsValue(pDs02Recv, "ChequeCurrency")
        If Currency.Trim = "" Then
            Currency = vppCurrAr
        End If
        ExchangeRate = Val(GetDsValue(pDs02Recv, "ExchangeRate"))

        CustBranchCode = ""
        Comments = "Deposit Receipt from [" & GetDsValue(pDs02Recv, "VoucherNumber") & "]"
        DeliveryContactNo = ""
        StaffCode = vpStaffId

        CustAddBlock = ""
        CustAddNos = ""
        CustAddFloor = ""
        CustAddUnit = ""
        CustAddBuilding = ""
        CustAddress1 = ""
        CustAddStreet = ""
        CustAddPostal = ""
        CustAddCity = ""
        CustAddState = ""
        CustAddCountry = ""
        CustTelephone = ""
        CustFax = ""
        Terms = ""
        TermsDay = 0
        CustAttention = ""

        Dim ds03Contact As New DataSet
        Select Case ContactType.ToUpper
            Case "COMPANY"
                ds03Contact = cls00Connection.getDataSet("SELECT * FROM m03Company WHERE ID='" & cls00Regional.String_Filter(CustCode) & "' ")
                If RowCount(ds03Contact) > 0 Then

                    CustAddBlock = GetDsValue(ds03Contact, "AddBlock")
                    CustAddNos = GetDsValue(ds03Contact, "AddNos")
                    CustAddFloor = GetDsValue(ds03Contact, "AddFloor")
                    CustAddUnit = GetDsValue(ds03Contact, "AddUnit")
                    CustAddBuilding = GetDsValue(ds03Contact, "AddBuilding")
                    CustAddress1 = GetDsValue(ds03Contact, "Address1")
                    CustAddStreet = GetDsValue(ds03Contact, "AddStreet")
                    CustAddPostal = GetDsValue(ds03Contact, "AddPostal")
                    CustAddCity = GetDsValue(ds03Contact, "AddCity")
                    CustAddState = GetDsValue(ds03Contact, "AddState")
                    CustAddCountry = GetDsValue(ds03Contact, "AddCountry")
                    CustTelephone = GetDsValue(ds03Contact, "Telephone")
                    CustFax = GetDsValue(ds03Contact, "Fax")
                    Terms = GetDsValue(ds03Contact, "ArTerm")
                    CustAttention = GetDsValue(ds03Contact, "ContactPerson")
                End If

            Case "PERSON"
                ds03Contact = cls00Connection.getDataSet("SELECT * FROM m03Person WHERE ID='" & cls00Regional.String_Filter(CustCode) & "' ")
                If RowCount(ds03Contact) > 0 Then

                    CustAddBlock = GetDsValue(ds03Contact, "AddBlock")
                    CustAddNos = GetDsValue(ds03Contact, "AddNos")
                    CustAddFloor = GetDsValue(ds03Contact, "AddFloor")
                    CustAddUnit = GetDsValue(ds03Contact, "AddUnit")
                    CustAddBuilding = GetDsValue(ds03Contact, "AddBuilding")
                    CustAddress1 = GetDsValue(ds03Contact, "Address1")
                    CustAddStreet = GetDsValue(ds03Contact, "AddStreet")
                    CustAddPostal = GetDsValue(ds03Contact, "AddPostal")
                    CustAddCity = GetDsValue(ds03Contact, "AddCity")
                    CustAddState = GetDsValue(ds03Contact, "AddState")
                    CustAddCountry = GetDsValue(ds03Contact, "AddCountry")
                    CustTelephone = GetDsValue(ds03Contact, "TelMobile")
                    Terms = GetDsValue(ds03Contact, "ArTerm")
                    CustAttention = GetDsValue(ds03Contact, "Name")

                End If
        End Select

        If CustBranchCode.Trim <> "" And ContactType.ToUpper = "COMPANY" Then
            ds03Contact = cls00Connection.getDataSet(" SELECT * FROM m03CompanyBranch WHERE CompanyID ='" & cls00Regional.String_Filter(CustCode) & "' and BranchID='" & cls00Regional.String_Filter(CustBranchCode) & "' ")
            If RowCount(ds03Contact) > 0 Then

                CustAddBlock = GetDsValue(ds03Contact, "AddBlock")
                CustAddNos = GetDsValue(ds03Contact, "AddNos")
                CustAddFloor = GetDsValue(ds03Contact, "AddFloor")
                CustAddUnit = GetDsValue(ds03Contact, "AddUnit")
                CustAddBuilding = GetDsValue(ds03Contact, "AddBuilding")
                CustAddress1 = GetDsValue(ds03Contact, "Address1")
                CustAddStreet = GetDsValue(ds03Contact, "AddStreet")
                CustAddPostal = GetDsValue(ds03Contact, "AddPostal")
                CustAddCity = GetDsValue(ds03Contact, "AddCity")
                CustAddState = GetDsValue(ds03Contact, "AddState")
                CustAddCountry = GetDsValue(ds03Contact, "AddCountry")
                CustTelephone = GetDsValue(ds03Contact, "Telephone")
                CustFax = GetDsValue(ds03Contact, "Fax")

            End If
        End If

        TermsDay = Val(cls00Common.pGetFiledValue("m02Terms", "TERMSDAY", "Terms", Terms, vpConnStr))
        VoucherNumber = Strings.Left(VoucherNumber, pGetFieldLength(dsLength, "VoucherNumber"))
        ContactType = Strings.Left(ContactType, pGetFieldLength(dsLength, "ContactType"))
        CustCode = Strings.Left(CustCode, pGetFieldLength(dsLength, "CustCode"))
        CustName = Strings.Left(CustName, pGetFieldLength(dsLength, "CustName"))
        Currency = Strings.Left(Currency, pGetFieldLength(dsLength, "Currency"))
        CustBranchCode = Strings.Left(CustBranchCode, pGetFieldLength(dsLength, "CustBranchCode"))
        Comments = Strings.Left(Comments, pGetFieldLength(dsLength, "Comments"))
        CustAttention = Strings.Left(CustAttention, pGetFieldLength(dsLength, "CustAttention"))
        DeliveryContactNo = Strings.Left(DeliveryContactNo, pGetFieldLength(dsLength, "DeliveryContactNo"))
        Dim entryStaff As String = Strings.Left(vpStaffId, pGetFieldLength(dsLength, "entryStaff"))
        CustAddBlock = Strings.Left(CustAddBlock, pGetFieldLength(dsLength, "CustAddBlock"))
        CustAddNos = Strings.Left(CustAddNos, pGetFieldLength(dsLength, "CustAddNos"))
        CustAddFloor = Strings.Left(CustAddFloor, pGetFieldLength(dsLength, "CustAddFloor"))
        CustAddUnit = Strings.Left(CustAddUnit, pGetFieldLength(dsLength, "CustAddUnit"))
        CustAddBuilding = Strings.Left(CustAddBuilding, pGetFieldLength(dsLength, "CustAddBuilding"))
        CustAddress1 = Strings.Left(CustAddress1, pGetFieldLength(dsLength, "CustAddress1"))
        CustAddStreet = Strings.Left(CustAddStreet, pGetFieldLength(dsLength, "CustAddStreet"))
        CustAddPostal = Strings.Left(CustAddPostal, pGetFieldLength(dsLength, "CustAddPostal"))
        CustAddCity = Strings.Left(CustAddCity, pGetFieldLength(dsLength, "CustAddCity"))
        CustAddState = Strings.Left(CustAddState, pGetFieldLength(dsLength, "CustAddState"))
        CustAddCountry = Strings.Left(CustAddCountry, pGetFieldLength(dsLength, "CustAddCountry"))
        CustTelephone = Strings.Left(CustTelephone, pGetFieldLength(dsLength, "CustTelephone"))
        CustFax = Strings.Left(CustFax, pGetFieldLength(dsLength, "CustFax"))
        LedgerCode = Strings.Left(GetDsValue(pDs02Recv, "LedgerCode"), pGetFieldLength(dsLength, "LedgerCode"))
        SubLedgerCode = Strings.Left(GetDsValue(pDs02Recv, "SubLedgerCode"), pGetFieldLength(dsLength, "SubLedgerCode"))
        Dim deviceID As String = Strings.Left(SystemInformation.ComputerName, pGetFieldLength(dsLength, "WebCreateDeviceID"))
        StaffCode = Strings.Left(StaffCode, pGetFieldLength(dsLength, "StaffCode"))
        ReferenceOUR = Strings.Left(ReferenceOUR, pGetFieldLength(dsLength, "ReferenceOUR"))

        dsLength.Clear()
        dsLength.Dispose()

        Dim strSql As String = " UPDATE m02Sales SET " &
                        " salesDate =@salesDate, " &
                        " DueDate=@salesDate," &
                        " VoucherNumber=@VoucherNumber , " &
                        " PostStatus='O' , " &
                        " GlStatus='O' , " &
                        " PaidStatus='O' , " &
                        " ExchangeRate=@ExchangeRate , " &
                        " DocType =@DocType, " &
                        " DocPrefix=@DocPrefix , " &
                        " CalendarPeriod=@CalendarPeriod , " &
                        " GlPeriod=@GlPeriod , " &
                        " MainDetRef =@MainDetRef, " &
                        " ContactType=@ContactType , " &
                        " CustCode=@CustCode , " &
                        " CustName=@CustName , " &
                        " Currency=@Currency , " &
                        " CustBranchCode=@CustBranchCode , " &
                        " Comments=@Comments , " &
                        " CustAttention=@CustAttention , " &
                        " DeliveryAttention=@DeliveryAttention , " &
                        " DeliveryContactNo=@DeliveryContactNo , " &
                        " StaffCode=@StaffCode , " &
                        " CustAddBlock=@CustAddBlock , " &
                        " CustAddNos=@CustAddNos , " &
                        " CustAddFloor=@CustAddFloor , " &
                        " CustAddUnit=@CustAddUnit , " &
                        " CustAddBuilding=@CustAddBuilding , " &
                        " CustAddress1=@CustAddress1 , " &
                        " CustAddStreet  =@CustAddStreet   ," &
                        " CustAddPostal  =@CustAddPostal   ," &
                        " CustAddCity  =@CustAddCity   ," &
                        " CustAddState  =@CustAddState   ," &
                        " CustAddCountry  =@CustAddCountry   ," &
                        " CustTelephone  =@CustTelephone   ," &
                        " CustFax  =@CustFax   ," &
                        " FaxNo  =@FaxNo   ," &
                        " LedgerCode  =@LedgerCode   ," &
                        " SubLedgerCode  =@SubLedgerCode   ," &
                        " Source  =@Source   ," &
                        " SourceRef  =@SourceRef   ," &
                        " SourceSQLID  =@SourceSQLID   ," &
                        " ReferenceOUR  =@ReferenceOUR   ," &
                        " WebCreateDeviceID  =@deviceID   ," &
                        " WebCreateSource='ZS'   ," &
                        " CreateDeviceID  =@deviceID   ," &
                        " CreateSource='ZS'   ," &
                        " FlowFrom='ZS'   ," &
                        " FlowTo='ZS'   ," &
                        " EditSource='ZS'   ," &
                        " LastEditDevice  =@deviceID   ," &
                        " WebFlowFrom='ZS'   ," &
                        " WebFlowTo='ZS'   ," &
                        " WebEditSource='ZS'   ," &
                        " WebLastEditDevice  =@deviceID   ," &
                        " SequenceJump  =10   ," &
                        " STAFFID  =@entryStaff   ," &
                        " EntryDate  =GetDate()   ," &
                        " LastAddEditStaff  =@entryStaff   ," &
                        " LastAddEdit  =GetDate()  " &
                        " WHERE Code =@Code "

        Dim conn As New SqlConnection(vpConnStr)
        conn.Open()

        ' Create SQL Command
        Dim cmdSql As SqlCommand = conn.CreateCommand()
        cmdSql.CommandText = strSql

        ' Add Parameter
        cmdSql.Parameters.Add(New SqlParameter("@salesDate", SqlDbType.DateTime)).Value = salesDate
        cmdSql.Parameters.Add(New SqlParameter("@VoucherNumber", SqlDbType.NVarChar)).Value = VoucherNumber
        cmdSql.Parameters.Add(New SqlParameter("@ExchangeRate", SqlDbType.Decimal)).Value = ExchangeRate
        cmdSql.Parameters.Add(New SqlParameter("@DocType", SqlDbType.NVarChar)).Value = pDocType
        cmdSql.Parameters.Add(New SqlParameter("@DocPrefix", SqlDbType.NVarChar)).Value = DocPrefix
        cmdSql.Parameters.Add(New SqlParameter("@CalendarPeriod", SqlDbType.NVarChar)).Value = CalendarPeriod
        cmdSql.Parameters.Add(New SqlParameter("@GlPeriod", SqlDbType.NVarChar)).Value = GlPeriod
        cmdSql.Parameters.Add(New SqlParameter("@MainDetRef", SqlDbType.NVarChar)).Value = ""
        cmdSql.Parameters.Add(New SqlParameter("@ContactType", SqlDbType.NVarChar)).Value = ContactType
        cmdSql.Parameters.Add(New SqlParameter("@CustCode", SqlDbType.NVarChar)).Value = CustCode
        cmdSql.Parameters.Add(New SqlParameter("@CustName", SqlDbType.NVarChar)).Value = CustName
        cmdSql.Parameters.Add(New SqlParameter("@Currency", SqlDbType.NVarChar)).Value = Currency
        cmdSql.Parameters.Add(New SqlParameter("@CustBranchCode", SqlDbType.NVarChar)).Value = CustBranchCode
        cmdSql.Parameters.Add(New SqlParameter("@Comments", SqlDbType.NVarChar)).Value = Comments
        cmdSql.Parameters.Add(New SqlParameter("@CustAttention", SqlDbType.NVarChar)).Value = CustAttention
        cmdSql.Parameters.Add(New SqlParameter("@DeliveryAttention", SqlDbType.NVarChar)).Value = CustAttention
        cmdSql.Parameters.Add(New SqlParameter("@DeliveryContactNo", SqlDbType.NVarChar)).Value = DeliveryContactNo
        cmdSql.Parameters.Add(New SqlParameter("@StaffCode", SqlDbType.NVarChar)).Value = StaffCode
        cmdSql.Parameters.Add(New SqlParameter("@CustAddBlock", SqlDbType.NVarChar)).Value = CustAddBlock
        cmdSql.Parameters.Add(New SqlParameter("@CustAddNos", SqlDbType.NVarChar)).Value = CustAddNos
        cmdSql.Parameters.Add(New SqlParameter("@CustAddFloor", SqlDbType.NVarChar)).Value = CustAddFloor
        cmdSql.Parameters.Add(New SqlParameter("@CustAddUnit", SqlDbType.NVarChar)).Value = CustAddUnit
        cmdSql.Parameters.Add(New SqlParameter("@CustAddBuilding", SqlDbType.NVarChar)).Value = CustAddBuilding
        cmdSql.Parameters.Add(New SqlParameter("@CustAddress1", SqlDbType.NVarChar)).Value = CustAddress1
        cmdSql.Parameters.Add(New SqlParameter("@CustAddStreet", SqlDbType.NVarChar)).Value = CustAddStreet
        cmdSql.Parameters.Add(New SqlParameter("@CustAddPostal", SqlDbType.NVarChar)).Value = CustAddPostal
        cmdSql.Parameters.Add(New SqlParameter("@CustAddCity", SqlDbType.NVarChar)).Value = CustAddCity
        cmdSql.Parameters.Add(New SqlParameter("@CustAddState", SqlDbType.NVarChar)).Value = CustAddState
        cmdSql.Parameters.Add(New SqlParameter("@CustAddCountry", SqlDbType.NVarChar)).Value = CustAddCountry
        cmdSql.Parameters.Add(New SqlParameter("@CustTelephone", SqlDbType.NVarChar)).Value = CustTelephone
        cmdSql.Parameters.Add(New SqlParameter("@CustFax", SqlDbType.NVarChar)).Value = CustFax
        cmdSql.Parameters.Add(New SqlParameter("@FaxNo", SqlDbType.NVarChar)).Value = CustFax
        cmdSql.Parameters.Add(New SqlParameter("@LedgerCode", SqlDbType.NVarChar)).Value = LedgerCode
        cmdSql.Parameters.Add(New SqlParameter("@SubLedgerCode", SqlDbType.NVarChar)).Value = SubLedgerCode
        cmdSql.Parameters.Add(New SqlParameter("@Source", SqlDbType.NVarChar)).Value = Source
        cmdSql.Parameters.Add(New SqlParameter("@SourceRef", SqlDbType.NVarChar)).Value = SourceRef
        cmdSql.Parameters.Add(New SqlParameter("@SourceSQLID", SqlDbType.Decimal)).Value = SourceSQLID
        cmdSql.Parameters.Add(New SqlParameter("@ReferenceOUR", SqlDbType.NVarChar)).Value = ReferenceOUR
        cmdSql.Parameters.Add(New SqlParameter("@deviceID", SqlDbType.NVarChar)).Value = deviceID
        cmdSql.Parameters.Add(New SqlParameter("@entryStaff", SqlDbType.NVarChar)).Value = entryStaff
        cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = intSqlCode

        ' Execute SQL Query
        cmdSql.ExecuteNonQuery()
        Call cls00Common.pProcessNullFields("m02Sales", vpConnStr, "code=" & intSqlCode)

        pGenDepositCreditNoteHeader = VoucherNumber
    End Function

    Private Sub pGenDepositCreditNoteDetail(ByVal pVoucherNumber As String, ByVal pDs02Recv As DataSet)
        Dim conn As New SqlConnection(vpConnStr)

        Dim DQuantity As Decimal = 0, DUnitBase As Decimal = 0, DUnitOriginal As Decimal = 0, DExchangeRate As Decimal = 0, DValueOriginal As Decimal = 0,
            DValueBase As Decimal = 0, DTaxBase As Decimal = 0, DAppliedOriginal As Decimal = 0, DAppliedBase As Decimal = 0, DGstOriginal As Decimal = 0,
            DGstBase As Decimal = 0, DGstRate As Decimal = 0, DDiscP As Decimal = 0, SubGstRate As Decimal = 0, DSubGstRate As Decimal = 0,
            DAvgCost As Decimal = 0, DCostValue As Decimal = 0

        Dim DGst As String = "", DLedgerCode As String = "", DLedgerName As String = "", DSubLedgerCode As String = "", DDescription As String = ""
        Dim intSqlCode As Integer = cls02Sales.InitSqlCode("m02SalesDet", "VoucherNumber", "STAFFID", vpStaffId, vpConnStr)

        Try
            Dim strSql As String = " UPDATE m02SalesDet SET " &
                                    " VoucherNumber =@txtDVoucherNumber, " &
                                    " Sequence =@txtDSequence," &
                                    " SubCode=@txtDSubCode," &
                                    " LedgerCode=@txtDLedgerCode , " &
                                    " LedgerName=@txtDLedgerName , " &
                                    " SubLedgerCode=@txtDSubLedgerCode , " &
                                    " SONUMBER=@txtDSONUMBER , " &
                                    " RefType =@txtDRefType, " &
                                    " Gst=@txtDGst , " &
                                    " GstRate=@txtDGstRate , " &
                                    " ExchangeRate=@txtDExchangeRate , " &
                                    " Currency=@txtCurrency , " &
                                    " Quantity=@txtDQuantity , " &
                                    " UnitMs =@txtDUnitMs, " &
                                    " UnitOriginal=@txtDUnitOriginal , " &
                                    " UnitBase=@txtDUnitBase , " &
                                    " DiscP=@txtDDiscP , " &
                                    " TaxBase =@txtDTaxBase, " &
                                    " GstOriginal=@txtDGstOriginal , " &
                                    " GstBase=@txtDGstBase , " &
                                    " ValueOriginal=@txtDValueOriginal , " &
                                    " ValueBase =@txtDValueBase, " &
                                    " AppliedOriginal =@txtDAppliedOriginal, " &
                                    " AppliedBase=@txtDAppliedBase , " &
                                    " Description =@txtDDescription, " &
                                    " Comments =@txtDComments ," &
                                    " GroupId=@txtDGroupId ," &
                                    " DetailID=@txtDDetailID ," &
                                    " GrpDetName=@txtDGrpDetName ," &
                                    " ManualSlsCost=@setDManualSlsCost  ," &
                                    " AvgCost =@txtDAvgCost  ," &
                                    " CostValue =@txtDCostValue  ," &
                                    " TrCode =@setDTrCode  ," &
                                    " SubCat =@setDSubCat  ," &
                                    " MainRefCode =@setDMainRefCode  ," &
                                    " CostCode =@txtDCOSTCODE  ," &
                                    " ItemCode =@txtDItemCode  ," &
                                    " ClaimReten =@setDClaimReten  ," &
                                    " Department =@setDDepartment  ," &
                                    " SubTaxCode =@setSubTaxCode  ," &
                                    " subUnitOriginal =@setDsubUnitOriginal  ," &
                                    " subValueOriginal =@setDsubValueOriginal  ," &
                                    " SubGSTOriginal  =@setDSubGSTOriginal   ," &
                                    " SubUnitBase  =@setDSubUnitBase   ," &
                                    " subValueBase  =@setDsubValueBase   ," &
                                    " subGSTBase  =@setDsubGSTBase   ," &
                                    " SubGstRate  =@setDSubGstRate   ," &
                                    " subTaxBase  =@setDsubTaxBase   ," &
                                    " VONumber  =@setDVONumber , " &
                                    " STAFFID=@vSTAFFID," &
                                    " EntryDate=@vEntryDate," &
                                    " LastAddEdit=@vLastAddEdit," &
                                    " LastAddEditstaff=@vLastAddEditstaff," &
                                    " WebCreateDeviceID = @txtWebCreateDeviceID, " &
                                    " WebCreateSource = @txtWebCreateSource, " &
                                    " CreateDeviceID = @txtCreateDeviceID, " &
                                    " CreateSource = @txtCreateSource, " &
                                    " FlowFrom = @txtFlowFrom, " &
                                    " FlowTo = @txtFlowTo, " &
                                    " EditSource = @txtEditSource, " &
                                    " LastEditDevice = @txtLastEditDevice, " &
                                    " WebFlowFrom = @txtWebFlowFrom, " &
                                    " WebFlowTo = @txtWebFlowTo, " &
                                    " WebEditSource = @txtWebEditSource, " &
                                    " WebLastEditDevice = @txtWebLastEditDevice, " &
                                    " SoCode=@setSoCode  " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            Dim dsLength As New DataSet
            dsLength = pGetTableFields("m02SalesDet", vpConnStr)

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSequence", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSONUMBER", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGst", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDComments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGroupId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDetailID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGrpDetName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDManualSlsCost", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDTrCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubCat", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDMainRefCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCOSTCODE", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDItemCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDClaimReten", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDDepartment", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setSubTaxCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@setDVONumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDiscP", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGstBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAppliedBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDAvgCost", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCostValue", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubUnitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubValueOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubGSTOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubUnitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubValueBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubGSTBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDSubGstRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@setDsubTaxBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@setSoCode", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vLastAddEditstaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCreateDeviceID", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtCreateSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebCreateDeviceID", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtWebCreateSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtWebFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebFlowTo", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebEditSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtWebLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsLength, "VoucherNumber"))
            Dim pSequence As String = ""
            If cls02Sales.pMaxSequence(pVoucherNumber) + 10 <= 999999 Then
                pSequence = Format(cls02Sales.pMaxSequence(pVoucherNumber) + 10, "000-000")
            Else
                pSequence = Format(cls02Sales.pMaxSequence(pVoucherNumber), "000-000")
            End If
            If pSequence = "" Then
                pSequence = "000-000"
            End If

            DLedgerCode = GetDsValue(pDs02Recv, "LedgerCode")
            DLedgerName = GetDsValue(pDs02Recv, "LedgerName")
            DSubLedgerCode = GetDsValue(pDs02Recv, "SubLedgerCode")

            cmdSql.Parameters("@txtDSequence").Value = Strings.Left(pSequence, pGetFieldLength(dsLength, "Sequence"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left("DEPS", pGetFieldLength(dsLength, "SubCode"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(DLedgerCode, pGetFieldLength(dsLength, "LedgerCode"))
            cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(DLedgerName, pGetFieldLength(dsLength, "LedgerName"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(DSubLedgerCode, pGetFieldLength(dsLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDSONUMBER").Value = ""
            cmdSql.Parameters("@setSoCode").Value = 0
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(GetDsValue(pDs02Recv, "RefType"), pGetFieldLength(dsLength, "RefType"))

            DExchangeRate = 1
            DQuantity = -Val(GetDsValue(pDs02Recv, "Quantity"))
            DUnitOriginal = Val(GetDsValue(pDs02Recv, "UnitOriginal"))
            DUnitBase = Val(GetDsValue(pDs02Recv, "UnitBase"))
            DDiscP = 0
            DValueOriginal = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitOriginal) * (100 - Val(DDiscP)) / 100, 2)
            DValueBase = cls00Regional.Number_Round(Val(DQuantity) * Val(DUnitBase) * (100 - Val(DDiscP)) / 100, 2)
            DTaxBase = Val(DValueBase)

            DGst = GetDsValue(pDs02Recv, "GST")
            DGstRate = Val(GetDsValue(pDs02Recv, "GSTRate"))

            DGstOriginal = Val(DValueOriginal) * DGstRate / 100
            DGstBase = Val(DValueBase) * DGstRate / 100
            DAppliedOriginal = Val(DValueOriginal) + Val(DGstOriginal)
            DAppliedBase = Val(DValueBase) + Val(DGstBase)

            DDescription = "Deposit Receipt From " & GetDsValue(pDs02Recv, "VoucherNumber")

            cmdSql.Parameters("@txtDGst").Value = Strings.Left(DGst, pGetFieldLength(dsLength, "Gst"))
            cmdSql.Parameters("@txtDGstRate").Value = DGstRate
            cmdSql.Parameters("@txtDExchangeRate").Value = DExchangeRate
            cmdSql.Parameters("@txtCurrency").Value = Strings.Left(GetDsValue(pDs02Recv, "ChequeCurrency"), pGetFieldLength(dsLength, "Currency"))
            cmdSql.Parameters("@txtDQuantity").Value = DQuantity
            cmdSql.Parameters("@txtDUnitMs").Value = Strings.Left(GetDsValue(pDs02Recv, "UnitMs"), pGetFieldLength(dsLength, "UnitMs"))
            cmdSql.Parameters("@txtDUnitOriginal").Value = DUnitOriginal
            cmdSql.Parameters("@txtDUnitBase").Value = DUnitBase
            cmdSql.Parameters("@txtDDiscP").Value = DDiscP
            cmdSql.Parameters("@txtDTaxBase").Value = DTaxBase
            cmdSql.Parameters("@txtDGstOriginal").Value = DGstOriginal
            cmdSql.Parameters("@txtDGstBase").Value = DGstBase
            cmdSql.Parameters("@txtDValueOriginal").Value = DValueOriginal
            cmdSql.Parameters("@txtDValueBase").Value = DValueBase
            cmdSql.Parameters("@txtDAppliedOriginal").Value = DAppliedOriginal
            cmdSql.Parameters("@txtDAppliedBase").Value = DAppliedBase
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(DDescription, pGetFieldLength(dsLength, "Description"))
            cmdSql.Parameters("@txtDComments").Value = ""
            cmdSql.Parameters("@txtDAvgCost").Value = 0
            cmdSql.Parameters("@txtDCostValue").Value = 0
            cmdSql.Parameters("@setDsubUnitOriginal").Value = 0
            cmdSql.Parameters("@setDsubValueOriginal").Value = 0
            cmdSql.Parameters("@setDSubGSTOriginal").Value = 0
            cmdSql.Parameters("@setDSubUnitBase").Value = 0
            cmdSql.Parameters("@setDsubValueBase").Value = 0
            cmdSql.Parameters("@setDsubGSTBase").Value = 0
            cmdSql.Parameters("@setDSubGstRate").Value = DSubGstRate
            cmdSql.Parameters("@setDsubTaxBase").Value = 0
            cmdSql.Parameters("@txtDGroupId").Value = ""
            cmdSql.Parameters("@txtDDetailID").Value = ""
            cmdSql.Parameters("@txtDGrpDetName").Value = ""
            cmdSql.Parameters("@setDManualSlsCost").Value = "N"
            cmdSql.Parameters("@setDTrCode").Value = ""
            cmdSql.Parameters("@setDSubCat").Value = ""
            cmdSql.Parameters("@setDMainRefCode").Value = ""
            cmdSql.Parameters("@txtDCOSTCODE").Value = ""
            cmdSql.Parameters("@txtDItemCode").Value = ""
            cmdSql.Parameters("@setDClaimReten").Value = ""
            cmdSql.Parameters("@setDDepartment").Value = ""
            cmdSql.Parameters("@setSubTaxCode").Value = ""
            cmdSql.Parameters("@setDVONumber").Value = ""
            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsLength, "STAFFID"))
            cmdSql.Parameters("@vEntryDate").Value = Now
            cmdSql.Parameters("@vLastAddEdit").Value = Now
            cmdSql.Parameters("@vLastAddEditstaff").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsLength, "LastAddEditstaff"))
            cmdSql.Parameters("@Code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m02SalesDet", vpConnStr, "code=" & intSqlCode)
        Catch ex As Exception
            Throw ex
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Public Sub m02Deposit_DEPU(ByVal pAction As String, ByVal pVoucherNumber As String, ByVal pARDetCode As Decimal, ByVal pDocType As String)
        Try
            If Not vppShowDepositOnStatement Then Exit Sub

            If pAction = "U" Then
                Call m02Deposit_DEPU_Update(pVoucherNumber, pARDetCode, pDocType)
            Else
                Call m02Deposit_DEPU_Reverse(pVoucherNumber, pARDetCode, pDocType)
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub m02Deposit_DEPU_Update(ByVal pVoucherNumber As String, ByVal pARDetCode As Decimal, ByVal pDocType As String)
        Try
            If pDocType = "RECV" Then
                Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.ReceiptDate, A.CalendarPeriod, A.GlPeriod, B.LedgerCode, B.SubLedgerCode, B.LedgerName, B.ItemCode FROM m02Recv A LEFT OUTER JOIN m02RecvDet B ON A.VoucherNumber=B.VoucherNumber " &
                                                             "WHERE B.CODE=" & pARDetCode)


                Dim VoucherNumber As String = ""
                Dim initSqlCode As Decimal = 0

                Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT CODE, VoucherNumber FROM m02Sales WHERE Source='DEPR' And SourceRef='" & cls00Regional.String_Filter(pVoucherNumber) & "' And SourceSQLID=" & pARDetCode)
                If RowCount(ds02Sales) > 0 Then
                    VoucherNumber = GetDsValue(ds02Sales, "VoucherNumber")
                    initSqlCode = Val(GetDsValue(ds02Sales, "Code"))
                    cls00Connection.UpdateData("DELETE FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "'")
                Else
                    VoucherNumber = cls00DocControl.DocControl_Add(vppDebitNotePrefix, vppDocWidthArin, GetDsValue(dsTmp, "CalendarPeriod"))
                    initSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
                End If

                ds02Sales.Clear()
                ds02Sales.Dispose()
                Dim receiptDate = CDate(GetDsValue(dsTmp, "ReceiptDate")).ToString("yyyy-MM-dd")
                Dim CalendarPeriod = GetDsValue(dsTmp, "CalendarPeriod")
                Dim GlPeriod = GetDsValue(dsTmp, "GlPeriod")
                Dim Comments As String = "Deposit Offset for " & GetDsValue(dsTmp, "ItemCode")

                Dim strSql As String = "UPDATE m02Sales SET " &
                                        "VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "', " &
                                        "SystemPrefix=Old.SystemPrefix, " &
                                        "DocType='ARDN', " &
                                        "DocPrefix='" & vppDebitNotePrefix & "', " &
                                        "SalesDate='" & receiptDate & "', " &
                                        "CalendarPeriod='" & CalendarPeriod & "', " &
                                        "GlPeriod='" & GlPeriod & "', " &
                                        "PostStatus='O', " &
                                        "GlStatus='O', " &
                                        "PaidStatus='O', " &
                                        "ReferenceOur=Old.ReferenceOur, " &
                                        "ReferenceYour=Old.ReferenceYour, " &
                                        "Project=Old.Project, " &
                                        "Terms=Old.Terms, " &
                                        "TermsDay=Old.TermsDay, " &
                                        "ContactType=Old.ContactType, " &
                                        "CustCode=Old.CustCode, " &
                                        "CustBranchCode=Old.CustBranchCode, " &
                                        "CustContactCode=Old.CustContactCode, " &
                                        "SupportCode=Old.SupportCode, " &
                                        "CustAttention=Old.CustAttention, " &
                                        "CustName=Old.CustName, " &
                                        "CustAddBlock=Old.CustAddBlock, " &
                                        "CustAddNos=Old.CustAddNos, " &
                                        "CustAddFloor=Old.CustAddFloor, " &
                                        "CustAddUnit=Old.CustAddUnit, " &
                                        "CustAddBuilding=Old.CustAddBuilding, " &
                                        "CustAddStreet=Old.CustAddStreet, " &
                                        "CustAddPostal=Old.CustAddPostal, " &
                                        "CustAddCity=Old.CustAddCity, " &
                                        "CustAddState=Old.CustAddState, " &
                                        "CustAddCountry=Old.CustAddCountry, " &
                                        "CustTelephone=Old.CustTelephone, " &
                                        "DueDate=Old.DueDate, " &
                                        "Currency=Old.Currency, " &
                                        "ExchangeRate=Old.ExchangeRate, " &
                                        "ValueBase=Old.ValueBase, " &
                                        "ValueOriginal=Old.ValueOriginal, " &
                                        "GstBase=Old.GstBase, " &
                                        "GstOriginal=Old.GstOriginal, " &
                                        "AppliedBase=Old.AppliedBase, " &
                                        "AppliedOriginal=Old.AppliedOriginal, " &
                                        "PaidOriginal=Old.PaidOriginal, " &
                                        "PaidBase=Old.PaidBase, " &
                                        "CreditBase=Old.CreditBase, " &
                                        "CreditOriginal=Old.CreditOriginal, " &
                                        "ReceiptBase=Old.ReceiptBase, " &
                                        "ReceiptOriginal=Old.ReceiptOriginal, " &
                                        "BalanceBase=Old.BalanceBase, " &
                                        "BalanceOriginal=Old.BalanceOriginal, " &
                                        "LedgerCode='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "LedgerCode")) & "', " &
                                        "SubLedgerCode='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "SubLedgerCode")) & "', " &
                                        "LedgerName='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "LedgerName")) & "', " &
                                        "SequenceMax=Old.SequenceMax, " &
                                        "SequenceJump=Old.SequenceJump, " &
                                        "Comments='" & cls00Regional.String_Filter(Comments) & "', " &
                                        "StaffCode='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                        "StaffId='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                        "ExchangePL=Old.ExchangePL, " &
                                        "CustAddress1=Old.CustAddress1, " &
                                        "CustFax=Old.CustFax, " &
                                        "UE=Old.UE, " &
                                        "GE=Old.GE, " &
                                        "EC=Old.EC, " &
                                        "AvgCost=Old.AvgCost, " &
                                        "CostValue=Old.CostValue, " &
                                        "PeriodPaid=Old.PeriodPaid, " &
                                        "PeriodCredit=Old.PeriodCredit, " &
                                        "GstInclusive=Old.GstInclusive, " &
                                        "ProspectID=Old.ProspectID, " &
                                        "DeliveryAddress1=Old.DeliveryAddress1, " &
                                        "DeliveryAddress2=Old.DeliveryAddress2, " &
                                        "PoNo=Old.PoNo, " &
                                        "Purpose=Old.Purpose, " &
                                        "VehNo=Old.VehNo, " &
                                        "Driver=Old.Driver, " &
                                        "PeriodBalance=Old.PeriodBalance, " &
                                        "RecvExGl=Old.RecvExGl, " &
                                        "JrnvExGl=Old.JrnvExGl, " &
                                        "GST=Old.GST, " &
                                        "Header=Old.Header, " &
                                        "Footer=Old.Footer, " &
                                        "Dealer=Old.Dealer, " &
                                        "Department=Old.Department, " &
                                        "OPeriodPaid=Old.OPeriodPaid, " &
                                        "OPeriodCredit=Old.OPeriodCredit, " &
                                        "OPeriodBalance=Old.OPeriodBalance, " &
                                        "AutoPost=Old.AutoPost, " &
                                        "Branch=Old.Branch, " &
                                        "PrintCounter=Old.PrintCounter, " &
                                        "DeliveryAttention=Old.DeliveryAttention, " &
                                        "DeliveryCompany=Old.DeliveryCompany, " &
                                        "DeliveryContactNo=Old.DeliveryContactNo, " &
                                        "DeliveryAddress3=Old.DeliveryAddress3, " &
                                        "GstRate=Old.GstRate, " &
                                        "SubTaxCode=Old.SubTaxCode, " &
                                        "SubGstRate=Old.SubGstRate, " &
                                        "ReadyStatus='O', " &
                                        "DeliveryStatus='O', " &
                                        "Location=Old.Location, " &
                                        "VehicleStatus='O', " &
                                        "AcctDocID=Old.AcctDocID, " &
                                        "MainDetRef=Old.MainDetRef, " &
                                        "SalesGRP=Old.SalesGRP, " &
                                        "CompanyGroup=Old.CompanyGroup, " &
                                        "LocateGrp=Old.LocateGrp, " &
                                        "BiLLHireFm=Old.BiLLHireFm, " &
                                        "BiLLHireTo=Old.BiLLHireTo, " &
                                        "LastBillHireNo=Old.LastBillHireNo, " &
                                        "Source='DEPR', " &
                                        "SOURCEREF='" & cls00Regional.String_Filter(pVoucherNumber) & "', " &
                                        "SOURCESQLID=" & pARDetCode & ", " &
                                        "chklte_chrg=Old.chklte_chrg, " &
                                        "RecurDocNo=Old.RecurDocNo, " &
                                        "ConsoldtNo=Old.ConsoldtNo, " &
                                        "ExcludeFromPOPlanner=Old.ExcludeFromPOPlanner, " &
                                        "DelPostalCode=Old.DelPostalCode, " &
                                        "UploadDate=Null, " &
                                        "FilePeriod=Old.FilePeriod, " &
                                        "FS='O', " &
                                        "SubmitStatus='O', " &
                                        "ApprovalStatus='O', " &
                                        "WebCreateDeviceID=Old.WebCreateDeviceID, " &
                                        "WebCreateSource='ZS', " &
                                        "WebFlowFrom='ZS', " &
                                        "WebFlowTo='ZS', " &
                                        "WebEditSource='ZS', " &
                                        "WebDeleteStatus='O', " &
                                        "WebLastEditDevice=Old.WebLastEditDevice, " &
                                        "CreateDeviceID=Old.CreateDeviceID, " &
                                        "CreateSource='ZS', " &
                                        "FlowFrom='ZS', " &
                                        "FlowTo='ZS', " &
                                        "EditSource='ZS', " &
                                        "DeleteStatus='O', " &
                                        "LastEditDevice=Old.LastEditDevice, " &
                                        "DelCountry=Old.DelCountry, " &
                                        "DeliveryID=Old.DeliveryID, " &
                                        "FaxNo=Old.FaxNo, " &
                                        "TempInv=Old.TempInv, " &
                                        "ExpCollectionDate=Old.ExpCollectionDate, " &
                                        "CustTelephone2=Old.CustTelephone2, " &
                                        "CustMobile=Old.CustMobile, " &
                                        "IsPosting=0, " &
                                        "DeliveryType=Old.DeliveryType, " &
                                        "SourceCompany=Old.SourceCompany, " &
                                        "RevaluationDate=Old.RevaluationDate, " &
                                        "RevaluationBaseAmt=Old.RevaluationBaseAmt, " &
                                        "SubmitCount=0, " &
                                        "URCST='O', " &
                                        "EmailCount=0, " &
                                        "DeliveryDate=Old.DeliveryDate, " &
                                        "MainCompInvoice=Old.MainCompInvoice, " &
                                        "EmailStatus='O', " &
                                        "EmailSentDt=Null, " &
                                        "EntryDate=GetDate(), " &
                                        "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                        "LastAddEdit=GetDate() " &
                                        " FROM (SELECT * FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "ItemCode")) & "') Old " &
                                        "WHERE  m02Sales.Code=" & initSqlCode
                cls00Connection.UpdateData(strSql)

                initSqlCode = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                strSql = "UPDATE m02SalesDet SET " &
                                        "VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "', " &
                                        "SubCode='DEPS', " &
                                        "MainRefCode=Old.MainRefCode, " &
                                        "RefType=Old.RefType, " &
                                        "CostCode=Old.CostCode, " &
                                        "Sequence=Old.Sequence, " &
                                        "Description='" & cls00Regional.String_Filter(Comments) & "', " &
                                        "Comments=Old.Comments, " &
                                        "Currency=Old.Currency, " &
                                        "Quantity=-Old.Quantity, " &
                                        "UnitMs=Old.UnitMs, " &
                                        "ExchangeRate=Old.ExchangeRate, " &
                                        "UnitOriginal=Old.UnitOriginal, " &
                                        "UnitBase=Old.UnitBase, " &
                                        "ValueOriginal=-Old.ValueOriginal, " &
                                        "ValueBase=-Old.ValueBase, " &
                                        "AppliedOriginal=-Old.AppliedOriginal, " &
                                        "AppliedBase=-Old.AppliedBase, " &
                                        "Gst=Old.Gst, " &
                                        "GstRate=Old.GstRate, " &
                                        "GstBase=-Old.GstBase, " &
                                        "GstOriginal=-Old.GstOriginal, " &
                                        "LedgerCode=Old.LedgerCode, " &
                                        "LedgerName=Old.LedgerName, " &
                                        "ItemCode=Old.ItemCode, " &
                                        "EC=Old.EC, " &
                                        "SubLedgerCode=Old.SubLedgerCode, " &
                                        "SubType=Old.SubType, " &
                                        "TaxBase=-Old.TaxBase, " &
                                        "Department=Old.Department, " &
                                        "GroupID=Old.GroupID, " &
                                        "DetailID=Old.DetailID, " &
                                        "GrpDetName=Old.GrpDetName, " &
                                        "SubTaxCode=Old.SubTaxCode, " &
                                        "subUnitOriginal=Old.subUnitOriginal, " &
                                        "subValueOriginal=Old.subValueOriginal, " &
                                        "SubGSTOriginal=Old.SubGSTOriginal, " &
                                        "SubUnitBase=Old.SubUnitBase, " &
                                        "subValueBase=Old.subValueBase, " &
                                        "SubGSTBase=Old.SubGSTBase, " &
                                        "SubGstRate=Old.SubGstRate, " &
                                        "SubTaxBase=Old.SubTaxBase, " &
                                        "staffid='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                        "LastAddEdit=GetDate(), " &
                                        "EntryDate=GetDate(), " &
                                        "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                        "ITEMSUBCODE=Old.ITEMSUBCODE, " &
                                        "RecurDocNo=Old.RecurDocNo, " &
                                        "WebCreateDeviceID=Old.WebCreateDeviceID, " &
                                        "WebCreateSource='ZS', " &
                                        "WebFlowFrom='ZS', " &
                                        "WebFlowTo='ZS', " &
                                        "WebEditSource='ZS', " &
                                        "WebDeleteStatus='O', " &
                                        "WebLastEditDevice=Old.WebLastEditDevice, " &
                                        "CreateDeviceID=Old.CreateDeviceID, " &
                                        "CreateSource='ZS', " &
                                        "FlowFrom='ZS', " &
                                        "FlowTo='ZS', " &
                                        "EditSource='ZS', " &
                                        "DeleteStatus='O', " &
                                        "LastEditDevice=Old.LastEditDevice, " &
                                        "WeekDays=Old.WeekDays, " &
                                        "WeekEnd=Old.WeekEnd, " &
                                        "BalanceOriginal=Old.BalanceOriginal, " &
                                        "BalanceBase=Old.BalanceBase, " &
                                        "JobOrder=Old.JobOrder, " &
                                        "ContactType=Old.ContactType, " &
                                        "CustName=Old.CustName, " &
                                        "CustCode=Old.CustCode, " &
                                        "CustBranchCode=Old.CustBranchCode " &
                                        " FROM (SELECT * FROM m02RecvDet WHERE CODE=" & pARDetCode & ") Old " &
                                        "WHERE  m02SalesDet.Code=" & initSqlCode
                cls00Connection.UpdateData(strSql)

                Call cls02Sales.UpdateHeaderBASE_GST(VoucherNumber)
                Call cls02GL.UpdateHeader(VoucherNumber, "ARIN")
                Call cls02Sales.Sales_RecalculateHeader_Recv_Jrnv(VoucherNumber)
                Call cls02Sales.Sales_RecalculateHeader_Recv_Jrnv_ExGl(VoucherNumber)
                Call cls02Sales.Sales_RecalculateHeader_Commission(VoucherNumber)
                Call Global.Z02Sales.M02SALES_UPDATE(cls00Common.pGetSqlCode("m02Sales", "VoucherNumber", VoucherNumber, vpConnStr), False)

                dsTmp.Clear()
                dsTmp.Dispose()
            Else
                Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.SalesDate, A.CalendarPeriod, A.GlPeriod, B.LedgerCode, B.SubLedgerCode, B.LedgerName FROM m02Sales A INNER JOIN m02SalesDet B ON A.VoucherNumber=B.VoucherNumber " &
                                                              "WHERE B.CODE=" & pARDetCode)

                Dim VoucherNumber As String = ""
                Dim initSqlCode As Decimal = 0

                Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT CODE, VoucherNumber FROM m02Sales WHERE Source='DEPU' And SourceRef='" & cls00Regional.String_Filter(pVoucherNumber) & "' And SourceSQLID=" & pARDetCode)
                If RowCount(ds02Sales) > 0 Then
                    VoucherNumber = GetDsValue(ds02Sales, "VoucherNumber")
                    initSqlCode = Val(GetDsValue(ds02Sales, "Code"))
                    cls00Connection.UpdateData("DELETE FROM m02SalesDet WHERE VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "'")
                Else
                    VoucherNumber = cls00DocControl.DocControl_Add(vppDebitNotePrefix, vppDocWidthArin, GetDsValue(dsTmp, "CalendarPeriod"))
                    initSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
                End If

                ds02Sales.Clear()
                ds02Sales.Dispose()
                Dim receiptDate = CDate(GetDsValue(dsTmp, "SalesDate")).ToString("yyyy-MM-dd")
                Dim CalendarPeriod = GetDsValue(dsTmp, "CalendarPeriod")
                Dim GlPeriod = GetDsValue(dsTmp, "GlPeriod")
                Dim Comments As String = "Deposit Offset for " & pVoucherNumber

                Dim strSql As String = "UPDATE m02Sales SET " &
                                    "VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "', " &
                                    "SystemPrefix=Old.SystemPrefix, " &
                                    "DocType='ARDN', " &
                                    "DocPrefix='" & vppDebitNotePrefix & "', " &
                                    "SalesDate='" & receiptDate & "', " &
                                    "CalendarPeriod='" & CalendarPeriod & "', " &
                                    "GlPeriod='" & GlPeriod & "', " &
                                    "PostStatus='O', " &
                                    "GlStatus='O', " &
                                    "PaidStatus='O', " &
                                    "ReferenceOur=Old.ReferenceOur, " &
                                    "ReferenceYour=Old.ReferenceYour, " &
                                    "Project=Old.Project, " &
                                    "Terms=Old.Terms, " &
                                    "TermsDay=Old.TermsDay, " &
                                    "ContactType=Old.ContactType, " &
                                    "CustCode=Old.CustCode, " &
                                    "CustBranchCode=Old.CustBranchCode, " &
                                    "CustContactCode=Old.CustContactCode, " &
                                    "SupportCode=Old.SupportCode, " &
                                    "CustAttention=Old.CustAttention, " &
                                    "CustName=Old.CustName, " &
                                    "CustAddBlock=Old.CustAddBlock, " &
                                    "CustAddNos=Old.CustAddNos, " &
                                    "CustAddFloor=Old.CustAddFloor, " &
                                    "CustAddUnit=Old.CustAddUnit, " &
                                    "CustAddBuilding=Old.CustAddBuilding, " &
                                    "CustAddStreet=Old.CustAddStreet, " &
                                    "CustAddPostal=Old.CustAddPostal, " &
                                    "CustAddCity=Old.CustAddCity, " &
                                    "CustAddState=Old.CustAddState, " &
                                    "CustAddCountry=Old.CustAddCountry, " &
                                    "CustTelephone=Old.CustTelephone, " &
                                    "DueDate=Old.DueDate, " &
                                    "Currency=Old.Currency, " &
                                    "ExchangeRate=Old.ExchangeRate, " &
                                    "ValueBase=Old.ValueBase, " &
                                    "ValueOriginal=Old.ValueOriginal, " &
                                    "GstBase=Old.GstBase, " &
                                    "GstOriginal=Old.GstOriginal, " &
                                    "AppliedBase=Old.AppliedBase, " &
                                    "AppliedOriginal=Old.AppliedOriginal, " &
                                    "PaidOriginal=Old.PaidOriginal, " &
                                    "PaidBase=Old.PaidBase, " &
                                    "CreditBase=Old.CreditBase, " &
                                    "CreditOriginal=Old.CreditOriginal, " &
                                    "ReceiptBase=Old.ReceiptBase, " &
                                    "ReceiptOriginal=Old.ReceiptOriginal, " &
                                    "BalanceBase=Old.BalanceBase, " &
                                    "BalanceOriginal=Old.BalanceOriginal, " &
                                    "LedgerCode='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "LedgerCode")) & "', " &
                                    "SubLedgerCode='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "SubLedgerCode")) & "', " &
                                    "LedgerName='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "LedgerName")) & "', " &
                                    "SequenceMax=Old.SequenceMax, " &
                                    "SequenceJump=Old.SequenceJump, " &
                                    "Comments='" & cls00Regional.String_Filter(Comments) & "', " &
                                    "StaffCode='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                    "StaffId='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                    "ExchangePL=Old.ExchangePL, " &
                                    "CustAddress1=Old.CustAddress1, " &
                                    "CustFax=Old.CustFax, " &
                                    "UE=Old.UE, " &
                                    "GE=Old.GE, " &
                                    "EC=Old.EC, " &
                                    "AvgCost=Old.AvgCost, " &
                                    "CostValue=Old.CostValue, " &
                                    "PeriodPaid=Old.PeriodPaid, " &
                                    "PeriodCredit=Old.PeriodCredit, " &
                                    "GstInclusive=Old.GstInclusive, " &
                                    "ProspectID=Old.ProspectID, " &
                                    "DeliveryAddress1=Old.DeliveryAddress1, " &
                                    "DeliveryAddress2=Old.DeliveryAddress2, " &
                                    "PoNo=Old.PoNo, " &
                                    "Purpose=Old.Purpose, " &
                                    "VehNo=Old.VehNo, " &
                                    "Driver=Old.Driver, " &
                                    "PeriodBalance=Old.PeriodBalance, " &
                                    "RecvExGl=Old.RecvExGl, " &
                                    "JrnvExGl=Old.JrnvExGl, " &
                                    "GST=Old.GST, " &
                                    "Header=Old.Header, " &
                                    "Footer=Old.Footer, " &
                                    "Dealer=Old.Dealer, " &
                                    "Department=Old.Department, " &
                                    "OPeriodPaid=Old.OPeriodPaid, " &
                                    "OPeriodCredit=Old.OPeriodCredit, " &
                                    "OPeriodBalance=Old.OPeriodBalance, " &
                                    "AutoPost=Old.AutoPost, " &
                                    "Branch=Old.Branch, " &
                                    "PrintCounter=Old.PrintCounter, " &
                                    "DeliveryAttention=Old.DeliveryAttention, " &
                                    "DeliveryCompany=Old.DeliveryCompany, " &
                                    "DeliveryContactNo=Old.DeliveryContactNo, " &
                                    "DeliveryAddress3=Old.DeliveryAddress3, " &
                                    "GstRate=Old.GstRate, " &
                                    "SubTaxCode=Old.SubTaxCode, " &
                                    "SubGstRate=Old.SubGstRate, " &
                                    "ReadyStatus='O', " &
                                    "DeliveryStatus='O', " &
                                    "Location=Old.Location, " &
                                    "VehicleStatus='O', " &
                                    "AcctDocID=Old.AcctDocID, " &
                                    "MainDetRef=Old.MainDetRef, " &
                                    "SalesGRP=Old.SalesGRP, " &
                                    "CompanyGroup=Old.CompanyGroup, " &
                                    "LocateGrp=Old.LocateGrp, " &
                                    "BiLLHireFm=Old.BiLLHireFm, " &
                                    "BiLLHireTo=Old.BiLLHireTo, " &
                                    "LastBillHireNo=Old.LastBillHireNo, " &
                                    "Source='DEPU', " &
                                    "SOURCEREF='" & cls00Regional.String_Filter(pVoucherNumber) & "', " &
                                    "SOURCESQLID=" & pARDetCode & ", " &
                                    "chklte_chrg=Old.chklte_chrg, " &
                                    "RecurDocNo=Old.RecurDocNo, " &
                                    "ConsoldtNo=Old.ConsoldtNo, " &
                                    "ExcludeFromPOPlanner=Old.ExcludeFromPOPlanner, " &
                                    "DelPostalCode=Old.DelPostalCode, " &
                                    "UploadDate=Null, " &
                                    "FilePeriod=Old.FilePeriod, " &
                                    "FS='O', " &
                                    "SubmitStatus='O', " &
                                    "ApprovalStatus='O', " &
                                    "WebCreateDeviceID=Old.WebCreateDeviceID, " &
                                    "WebCreateSource='ZS', " &
                                    "WebFlowFrom='ZS', " &
                                    "WebFlowTo='ZS', " &
                                    "WebEditSource='ZS', " &
                                    "WebDeleteStatus='O', " &
                                    "WebLastEditDevice=Old.WebLastEditDevice, " &
                                    "CreateDeviceID=Old.CreateDeviceID, " &
                                    "CreateSource='ZS', " &
                                    "FlowFrom='ZS', " &
                                    "FlowTo='ZS', " &
                                    "EditSource='ZS', " &
                                    "DeleteStatus='O', " &
                                    "LastEditDevice=Old.LastEditDevice, " &
                                    "DelCountry=Old.DelCountry, " &
                                    "DeliveryID=Old.DeliveryID, " &
                                    "FaxNo=Old.FaxNo, " &
                                    "TempInv=Old.TempInv, " &
                                    "ExpCollectionDate=Old.ExpCollectionDate, " &
                                    "CustTelephone2=Old.CustTelephone2, " &
                                    "CustMobile=Old.CustMobile, " &
                                    "IsPosting=0, " &
                                    "DeliveryType=Old.DeliveryType, " &
                                    "SourceCompany=Old.SourceCompany, " &
                                    "RevaluationDate=Old.RevaluationDate, " &
                                    "RevaluationBaseAmt=Old.RevaluationBaseAmt, " &
                                    "SubmitCount=0, " &
                                    "URCST='O', " &
                                    "EmailCount=0, " &
                                    "DeliveryDate=Old.DeliveryDate, " &
                                    "MainCompInvoice=Old.MainCompInvoice, " &
                                    "EmailStatus='O', " &
                                    "EmailSentDt=Null, " &
                                    "EntryDate=GetDate(), " &
                                    "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                    "LastAddEdit=GetDate() " &
                                    " FROM (SELECT * FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "') Old " &
                                    "WHERE  m02Sales.Code=" & initSqlCode
                cls00Connection.UpdateData(strSql)

                initSqlCode = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                strSql = "UPDATE m02SalesDet SET " &
                                    "VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "', " &
                                    "SubCode='DEPS', " &
                                    "MainRefCode=Old.MainRefCode, " &
                                    "RefType=Old.RefType, " &
                                    "CostCode=Old.CostCode, " &
                                    "Sequence=Old.Sequence, " &
                                    "Description='" & cls00Regional.String_Filter(Comments) & "', " &
                                    "Comments=Old.Comments, " &
                                    "Currency=Old.Currency, " &
                                    "Quantity=-Old.Quantity, " &
                                    "UnitMs=Old.UnitMs, " &
                                    "ExchangeRate=Old.ExchangeRate, " &
                                    "UnitOriginal=Old.UnitOriginal, " &
                                    "UnitBase=Old.UnitBase, " &
                                    "ValueOriginal=-Old.ValueOriginal, " &
                                    "ValueBase=-Old.ValueBase, " &
                                    "AppliedOriginal=-Old.AppliedOriginal, " &
                                    "AppliedBase=-Old.AppliedBase, " &
                                    "Gst=Old.Gst, " &
                                    "GstRate=Old.GstRate, " &
                                    "GstBase=-Old.GstBase, " &
                                    "GstOriginal=-Old.GstOriginal, " &
                                    "LedgerCode=Old.LedgerCode, " &
                                    "LedgerName=Old.LedgerName, " &
                                    "ItemCode=Old.ItemCode, " &
                                    "EC=Old.EC, " &
                                    "SubLedgerCode=Old.SubLedgerCode, " &
                                    "AvgCost=Old.AvgCost, " &
                                    "CostValue=-Old.CostValue, " &
                                    "SubType=Old.SubType, " &
                                    "DiscP=Old.DiscP, " &
                                    "TaxBase=-Old.TaxBase, " &
                                    "EstUnitCost=Old.EstUnitCost, " &
                                    "EstCostValue=-Old.EstCostValue, " &
                                    "SoCode=0, " &
                                    "SoNumber='', " &
                                    "Department=Old.Department, " &
                                    "ClaimReten=Old.ClaimReten, " &
                                    "TrCode=Old.TrCode, " &
                                    "SubCat=Old.SubCat, " &
                                    "GroupID=Old.GroupID, " &
                                    "DetailID=Old.DetailID, " &
                                    "GrpDetName=Old.GrpDetName, " &
                                    "VONumber=Old.VONumber, " &
                                    "DiscAuthorizedStaff=Old.DiscAuthorizedStaff, " &
                                    "SubTaxCode=Old.SubTaxCode, " &
                                    "subUnitOriginal=Old.subUnitOriginal, " &
                                    "subValueOriginal=Old.subValueOriginal, " &
                                    "SubGSTOriginal=Old.SubGSTOriginal, " &
                                    "SubUnitBase=Old.SubUnitBase, " &
                                    "subValueBase=Old.subValueBase, " &
                                    "SubGSTBase=Old.SubGSTBase, " &
                                    "SubGstRate=Old.SubGstRate, " &
                                    "SubTaxBase=Old.SubTaxBase, " &
                                    "ManualSlsCost=Old.ManualSlsCost, " &
                                    "staffid='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                    "LastAddEdit=GetDate(), " &
                                    "EntryDate=GetDate(), " &
                                    "LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                    "CostAuthStaff=Old.CostAuthStaff, " &
                                    "AuthReason=Old.AuthReason, " &
                                    "ITEMSUBCODE=Old.ITEMSUBCODE, " &
                                    "RecurDocNo=Old.RecurDocNo, " &
                                    "SourceRefSQL=Old.SourceRefSQL, " &
                                    "Rev_No=Old.Rev_No, " &
                                    "CartonID=Old.CartonID, " &
                                    "MenuOrderID=Old.MenuOrderID, " &
                                    "ItemGroup=Old.ItemGroup, " &
                                    "WebCreateDeviceID=Old.WebCreateDeviceID, " &
                                    "WebCreateSource='ZS', " &
                                    "WebFlowFrom='ZS', " &
                                    "WebFlowTo='ZS', " &
                                    "WebEditSource='ZS', " &
                                    "WebDeleteStatus='O', " &
                                    "WebLastEditDevice=Old.WebLastEditDevice, " &
                                    "CreateDeviceID=Old.CreateDeviceID, " &
                                    "CreateSource='ZS', " &
                                    "FlowFrom='ZS', " &
                                    "FlowTo='ZS', " &
                                    "EditSource='ZS', " &
                                    "DeleteStatus='O', " &
                                    "LastEditDevice=Old.LastEditDevice, " &
                                    "WeekDays=Old.WeekDays, " &
                                    "WeekEnd=Old.WeekEnd, " &
                                    "BalanceOriginal=Old.BalanceOriginal, " &
                                    "BalanceBase=Old.BalanceBase, " &
                                    "ExchangeRatePL=Old.ExchangeRatePL, " &
                                    "SpecialPrice=Old.SpecialPrice, " &
                                    "Brand=Old.Brand, " &
                                    "Origin=Old.Origin, " &
                                    "JobOrder=Old.JobOrder, " &
                                    "SourceRef=Old.SourceRef, " &
                                    "EventDate=Old.EventDate, " &
                                    "EventTime=Old.EventTime, " &
                                    "RiceQty=Old.RiceQty, " &
                                    "RiceUnitPrice=Old.RiceUnitPrice, " &
                                    "NoPax=Old.NoPax, " &
                                    "MenuPricePerPax=Old.MenuPricePerPax, " &
                                    "RefSqlCode=Old.RefSqlCode, " &
                                    "Points=Old.Points, " &
                                    "RevNoOfDays=Old.RevNoOfDays, " &
                                    "BrandDesc=Old.BrandDesc, " &
                                    "ContactType=Old.ContactType, " &
                                    "CustName=Old.CustName, " &
                                    "CustCode=Old.CustCode, " &
                                    "CompNo=Old.CompNo, " &
                                    "AssembleID=Old.AssembleID, " &
                                    "CustBranchCode=Old.CustBranchCode, " &
                                    "WebCode=0, " &
                                    "CustLocation=Old.CustLocation, " &
                                    "OldAvgCost=Old.OldAvgCost, " &
                                    "OldCostValue=Old.OldCostValue, " &
                                    "SrcModule=Old.SrcModule, " &
                                    "UnitWeight=Old.UnitWeight, " &
                                    "StkClass=Old.StkClass, " &
                                    "StkVolPerCtn=Old.StkVolPerCtn, " &
                                    "StkTotalVol=Old.StkTotalVol, " &
                                    "StkVolUnitMs=Old.StkVolUnitMs, " &
                                    "StkCategory=Old.StkCategory, " &
                                    "StkGroup=Old.StkGroup " &
                                    " FROM (SELECT * FROM m02SalesDet WHERE CODE=" & pARDetCode & ") Old " &
                                    "WHERE  m02SalesDet.Code=" & initSqlCode
                cls00Connection.UpdateData(strSql)

                Call cls02Sales.UpdateHeaderBASE_GST(VoucherNumber)
                Call cls02GL.UpdateHeader(VoucherNumber, "ARIN")
                Call Global.Z02Sales.M02SALES_UPDATE(cls00Common.pGetSqlCode("m02Sales", "VoucherNumber", VoucherNumber, vpConnStr), False)

                dsTmp.Clear()
                dsTmp.Dispose()
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub m02Deposit_DEPU_Reverse(ByVal pVoucherNumber As String, ByVal pARDetCode As Decimal, ByVal pDocType As String)
        Dim ds02Sales As DataSet = cls00Connection.getDataSet("SELECT VoucherNumber, CODE FROM m02Sales WHERE Source=" & IIf(pDocType = "RECV", "'DEPR'", "'DEPU'") & " And SourceRef='" & cls00Regional.String_Filter(pVoucherNumber) & "' And SourceSQLID=" & pARDetCode)
        If RowCount(ds02Sales) > 0 Then
            Dim CODE As Decimal = Val(GetDsValue(ds02Sales, "CODE"))
            Call m02Deposit_DEPS_ReverseOffsetJrnv(GetDsValue(ds02Sales, "VoucherNumber"), CODE)
            Call Global.Z02Sales.M02SALES_REVERSE(CODE, False)
            cls00Connection.UpdateData("UPDATE m02Sales SET PostStatus='V' WHERE CODE=" & CODE)
        End If

        ds02Sales.Clear()
        ds02Sales.Dispose()
    End Sub

    Public Sub m02Deposit_DEPS(ByVal pAction As String, ByVal pVoucherNumber As String, ByVal pARDetCode As Decimal, ByVal pSource As String)
        Try
            If pSource = "DEPU" Or pSource = "DEPR" Then
                If pAction = "U" Then
                    Call m02Deposit_DEPS_GenOffsetJrnv(pVoucherNumber, pARDetCode)
                End If
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub m02Deposit_DEPS_GenOffsetJrnv(ByVal pVoucherNumber As String, ByVal pARDetCode As Decimal)
        Try
            Dim VoucherNumber As String = m02Deposit_DEPS_GenOffsetJrnvHeader(pVoucherNumber, pARDetCode)
            Call m02Deposit_DEPS_GenOffsetJrnvDetail(VoucherNumber, pARDetCode)

            Call cls02GL.UpdateHeader(VoucherNumber, "JRNV")
            Call Global.z02Jrnv.m02Jrnv_Update(cls00Common.pGetSqlCode("m02Jrnv", "VoucherNumber", VoucherNumber, vpConnStr), False)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Function m02Deposit_DEPS_GenOffsetJrnvHeader(ByVal pVoucherNumber As String, ByVal pARDetCode As Decimal) As String
        Try
            m02Deposit_DEPS_GenOffsetJrnvHeader = ""

            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "'")

            Dim VoucherNumber As String = ""
            Dim initSqlCode As Decimal = 0

            Dim ds02Jrnv As DataSet = cls00Connection.getDataSet("SELECT DISTINCT A.CODE, A.VoucherNumber FROM m02Jrnv A INNER JOIN m02JrnvDet B ON A.VoucherNumber=B.VoucherNumber WHERE B.Sub='ARIN' And B.RefType='" & cls00Regional.String_Filter(pVoucherNumber) & "'")
            If RowCount(ds02Jrnv) > 0 Then
                VoucherNumber = GetDsValue(ds02Jrnv, "VoucherNumber")
                initSqlCode = Val(GetDsValue(ds02Jrnv, "Code"))
                cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "'")
            Else
                VoucherNumber = cls00DocControl.DocControl_Add(vppDEPJrnvPrefix, vppDocWidthJrnv, GetDsValue(dsTmp, "CalendarPeriod"))
                initSqlCode = cls02Jrnv.InitSqlCode("m02Jrnv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            End If

            ds02Jrnv.Clear()
            ds02Jrnv.Dispose()

            Dim strSql As String = "UPDATE m02Jrnv set " &
                                        " VoucherNumber =@txtVoucherNumber, " &
                                        " CalendarPeriod=@txtCalendarPeriod ," &
                                        " GlPeriod=@txtGlPeriod, " &
                                        " PostStatus=@txtPostStatus, " &
                                        " GlStatus=@txtGlStatus," &
                                        " JournalDate=@mskJournalDate," &
                                        " DebitBase=@txtDebitBase," &
                                        " DebitOriginal=@vDebitOriginal," &
                                        " CreditBase=@txtCreditBase," &
                                        " CreditOriginal=@vCreditOriginal," &
                                        " DifferenceBase=@txtDifferenceBase," &
                                        " Source='DEPO', " &
                                        " Comments=@txtComments, " &
                                        " StaffId=@txtStaffId, " &
                                        " EntryDate=@txtEntryDate , " &
                                        " LastAddEditStaff=@txtLastAddEditStaff, " &
                                        " LastAddEdit=@txtLastAddEdit, " &
                                        " Branch=@vBranch " &
                                        " WHERE CODE =@CODE "

            'Establish Connection
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02Jrnv", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCalendarPeriod", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPostStatus", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlStatus", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@mskJournalDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtDebitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDebitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCreditBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vCreditOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDifferenceBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtStaffId", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vBranch", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))

            ' Set Parameter Values
            cmdSql.Parameters("@txtVoucherNumber").Value = Strings.Left(VoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtCalendarPeriod").Value = Strings.Left(GetDsValue(dsTmp, "CalendarPeriod"), pGetFieldLength(dsFieldLength, "CalendarPeriod"))
            cmdSql.Parameters("@txtPostStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "PostStatus"))
            cmdSql.Parameters("@txtGlStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "GlStatus"))
            cmdSql.Parameters("@mskJournalDate").Value = IIf(IsDate(GetDsValue(dsTmp, "SalesDate")), GetDsValue(dsTmp, "SalesDate"), DBNull.Value)
            cmdSql.Parameters("@txtGlPeriod").Value = Strings.Left(GetDsValue(dsTmp, "GlPeriod"), pGetFieldLength(dsFieldLength, "GlPeriod"))
            cmdSql.Parameters("@txtDebitBase").Value = 0
            cmdSql.Parameters("@txtCreditBase").Value = 0
            cmdSql.Parameters("@txtDifferenceBase").Value = 0
            cmdSql.Parameters("@vDebitOriginal").Value = 0
            cmdSql.Parameters("@vCreditOriginal").Value = 0
            cmdSql.Parameters("@txtComments").Value = Strings.Left(GetDsValue(dsTmp, "Comments"), pGetFieldLength(dsFieldLength, "Comments"))
            cmdSql.Parameters("@txtStaffId").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "StaffId"))
            cmdSql.Parameters("@txtEntryDate").Value = Now
            cmdSql.Parameters("@txtLastAddEditStaff").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
            cmdSql.Parameters("@txtLastAddEdit").Value = Now
            cmdSql.Parameters("@vBranch").Value = Strings.Left(cls00Regional.Nothing_toString(cls03Staff.Staff_getBranch(vpStaffId)), pGetFieldLength(dsFieldLength, "Branch"))
            cmdSql.Parameters("@code").Value = initSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("m02Jrnv", vpConnStr, "code=" & initSqlCode)

            dsFieldLength.Clear()
            dsFieldLength.Dispose()

            dsTmp.Clear()
            dsTmp.Dispose()

            m02Deposit_DEPS_GenOffsetJrnvHeader = VoucherNumber
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Private Sub m02Deposit_DEPS_GenOffsetJrnvDetail(ByVal pVoucherNumber As String, ByVal pARDetCode As Decimal)
        Try
            Dim ds02ARDN As DataSet = cls00Connection.getDataSet("SELECT A.*, B.RefType FROM m02Sales A INNER JOIN m02SalesDet B ON A.VoucherNumber=B.VoucherNumber WHERE B.CODE=" & pARDetCode)

            Dim BalanceOriginal As Decimal = 0, BalanceBase As Decimal = 0
            Call cls02Sales.GetOutstandingBalanceValue(GetDsValue(ds02ARDN, "VoucherNumber"), BalanceOriginal, BalanceBase)
            Dim DebitOriginal As Decimal = BalanceOriginal, DebitBase As Decimal = BalanceBase

            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT A.* FROM m02Sales A INNER JOIN m02SalesDet B ON A.VoucherNumber=B.VoucherNumber " &
                                                              "WHERE A.PostStatus IN ('P', 'B') And B.RefType='" & cls00Regional.String_Filter(GetDsValue(ds02ARDN, "RefType")) & "' " &
                                                              "And A.ValueOriginal + A.GSTOriginal <> A.CreditOriginal + A.ReceiptOriginal " &
                                                              "And B.SubCode='DEPS' And A.DocType='ARCN' ORDER BY A.SalesDate")
            For i = 0 To RowCount(dsTmp) - 1
                If BalanceOriginal = 0 Then Exit For
                Dim Description As String = ""
                Dim CreditOriginal As Decimal = 0, CreditBase As Decimal = 0

                Description = cls00Regional.Nothing_toString(GetDsValue(dsTmp, "ReferenceYour", i)) & " " & cls00Regional.Nothing_toString(GetDsValue(dsTmp, "Comments", i))
                Description = Description.Replace("Deposit Receipt from", "Deposit Used for")

                Call cls02Sales.GetOutstandingBalanceValue(GetDsValue(dsTmp, "VoucherNumber", i), CreditOriginal, CreditBase)
                If CreditOriginal + BalanceOriginal <= 0 Then
                    CreditOriginal = -BalanceOriginal
                End If

                If CreditBase + BalanceBase <= 0 Then
                    CreditBase = -BalanceBase
                End If

                Call pAddJrnvDet(pVoucherNumber, GetDsValue(dsTmp, "VoucherNumber", i), "ARIN", GetDsValue(dsTmp, "ContactType", i), GetDsValue(dsTmp, "CustCode", i),
                                 GetDsValue(dsTmp, "CustName", i), GetDsValue(dsTmp, "LedgerCode", i), GetDsValue(dsTmp, "SubLedgerCode", i), GetDsValue(dsTmp, "Ledgername", i),
                                 Description, GetDsValue(dsTmp, "Currency", i), Val(GetDsValue(dsTmp, "ExchangeRate", i)), CreditOriginal, CreditBase)

                BalanceOriginal += CreditOriginal
                BalanceBase += CreditBase
            Next

            dsTmp.Clear()
            dsTmp.Dispose()

            Call pAddJrnvDet(pVoucherNumber, GetDsValue(ds02ARDN, "VoucherNumber"), "ARIN", GetDsValue(ds02ARDN, "ContactType"), GetDsValue(ds02ARDN, "CustCode"),
                             GetDsValue(ds02ARDN, "CustName"), GetDsValue(ds02ARDN, "LedgerCode"), GetDsValue(ds02ARDN, "SubLedgerCode"), GetDsValue(ds02ARDN, "Ledgername"),
                             cls00Regional.Nothing_toString(GetDsValue(ds02ARDN, "ReferenceYour")) & " " & cls00Regional.Nothing_toString(GetDsValue(ds02ARDN, "Comments")),
                             GetDsValue(ds02ARDN, "Currency"), Val(GetDsValue(ds02ARDN, "ExchangeRate")), DebitOriginal - BalanceOriginal, DebitBase - BalanceBase)

            ds02ARDN.Clear()
            ds02ARDN.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub pAddJrnvDet(ByVal pVoucherNumber As String, ByVal pRefType As String, ByVal pSub As String, ByVal pContactType As String,
                            ByVal pCustCode As String, ByVal pCustName As String, ByVal pLedgerCode As String, ByVal pSubLedgerCode As String,
                            ByVal pLedgerName As String, ByVal pDescription As String, ByVal pCurrency As String, ByVal pExchangeRate As Decimal,
                            ByVal pDebitOriginal As Decimal, ByVal pDebitBase As Decimal)
        Try
            Dim intSqlCode As Integer = cls02Jrnv.InitSqlCode("m02JrnvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If DBSetNull2Zero("m02JrnvDet", "Code", intSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

            Dim conn As New SqlConnection(vpConnStr)

            Dim strSql As String = " UPDATE m02JrnvDet SET " &
                                    " VoucherNumber =@txtDVoucherNumber, " &
                                    " sub=@txtDSubCode," &
                                    " ContactType=@txtDContactType, " &
                                    " CustCode =@txtDCustCode, " &
                                    " CustName =@txtDCustName, " &
                                    " RefType =@txtDRefType, " &
                                    " LedgerCode=@txtDLedgerCode , " &
                                    " SubLedgerCode=@txtDSubLedgerCode , " &
                                    " LedgerName=@txtDLedgerName , " &
                                    " Description =@txtDDescription, " &
                                    " Currency=@txtDOriginalCurrency , " &
                                    " ExchangeRate=@txtDExchangeRate , " &
                                    " DebitOriginal=@txtDDebitOriginal, " &
                                    " DebitBase=@txtDDebitBase, " &
                                    " CreditOriginal=@txtDCreditOriginal, " &
                                    " CreditBase=@txtDCreditBase, " &
                                    " Quantity=@txtDQuantity, " &
                                    " STAFFID=@vSTAFFID ," &
                                    " ENTRYDATE=@vENTRYDATE ," &
                                    " LASTADDEDIT=@vLASTADDEDIT ," &
                                    " LASTADDEDITSTAFF=@vLASTADDEDITSTAFF " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02JrnvDet", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()

            cmdSql.CommandText = strSql
            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDContactType", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCustCode", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCustName", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDebitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCreditOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDebitbase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCreditbase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vENTRYDATE", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLASTADDEDIT", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLASTADDEDITSTAFF", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left(pSub, pGetFieldLength(dsFieldLength, "sub"))
            cmdSql.Parameters("@txtDContactType").Value = Strings.Left(pContactType, pGetFieldLength(dsFieldLength, "ContactType"))
            cmdSql.Parameters("@txtDCustCode").Value = Strings.Left(pCustCode, pGetFieldLength(dsFieldLength, "CustCode"))
            cmdSql.Parameters("@txtDCustName").Value = Strings.Left(pCustName, pGetFieldLength(dsFieldLength, "CustName"))
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(pRefType, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(pLedgerCode, pGetFieldLength(dsFieldLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(pSubLedgerCode, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(pLedgerName, pGetFieldLength(dsFieldLength, "LedgerName"))
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left(pDescription, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(pCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            cmdSql.Parameters("@txtDExchangeRate").Value = pExchangeRate
            cmdSql.Parameters("@txtDDebitBase").Value = -pDebitBase
            cmdSql.Parameters("@txtDDebitOriginal").Value = -pDebitOriginal
            cmdSql.Parameters("@txtDCreditBase").Value = 0
            cmdSql.Parameters("@txtDCreditOriginal").Value = 0
            cmdSql.Parameters("@txtDQuantity").Value = 1
            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
            cmdSql.Parameters("@vENTRYDATE").Value = Now
            cmdSql.Parameters("@vLASTADDEDIT").Value = Now
            cmdSql.Parameters("@vLASTADDEDITSTAFF").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "LASTADDEDITSTAFF"))
            cmdSql.Parameters("@Code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()

            Call cls00Common.pProcessNullFields("m02JrnvDet", vpConnStr, "code=" & intSqlCode)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub m02Deposit_DEPS_ReverseOffsetJrnv(ByVal pVoucherNumber As String, ByVal pARDetCode As Decimal)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT DISTINCT A.CODE FROM m02Jrnv A INNER JOIN m02JrnvDet B ON A.VoucherNumber=B.VoucherNumber WHERE " &
                                                          "B.Sub='ARIN' And B.RefType='" & cls00Regional.String_Filter(pVoucherNumber) & "' ")

        For i = 0 To RowCount(dsTmp) - 1
            Call cls00Connection.UpdateData("UPDATE m02Jrnv SET StaffID='' WHERE CODE=" & Val(GetDsValue(dsTmp, "CODE", i)))
            Call Global.z02Jrnv.m02Jrnv_Reverse(Val(GetDsValue(dsTmp, "CODE", i)), False)
            Call cls00Connection.UpdateData("UPDATE m02Jrnv SET PostStatus='V' WHERE CODE=" & Val(GetDsValue(dsTmp, "CODE", i)))
        Next

        dsTmp.Clear()
        dsTmp.Dispose()


    End Sub

    Public Sub PaymentAutoGenInvoice(ByVal action As String, ByVal voucherNumber As String, ByVal paymentDate As Date, ByVal contactTypeAcc As String, ByVal customerCodeAcc As String,
                                     ByVal calendarPeriod As String, ByVal payvCode As Decimal,
                                     ByVal refType As String, ByVal detLedger As String, ByVal detSubLedger As String, ByVal detCurrency As String, ByVal detExRate As Decimal,
                                     ByVal detUnitOriginal As Decimal, ByVal detUnitBase As Decimal, ByVal detGST As String, ByVal detGSTRate As Decimal,
                                     ByVal detGSTBase As Decimal, ByVal detGSTOriginal As Decimal, ByVal isAdvancedPayment As Boolean)
        If Not vppPayvDepositAutoGenInvoice Then Exit Sub

        Dim pHeader As String = "", pDetail As String = ""
        If isAdvancedPayment Then
            pHeader = "m02Payable" : pDetail = "m02PayableDet"
        Else pHeader = "m02Sales" : pDetail = "m02SalesDet"
        End If

        Dim code As Decimal = 0
        Using dsHeader As DataSet = cls00Connection.getDataSet("SELECT CODE, PostStatus, VoucherNumber FROM " & pHeader & " WHERE DocuType='PAYV' And DocuSubType='DEPO' And 
                                                                 DocuID='" & cls00Regional.String_Filter(voucherNumber) & "' And DocuSubID='" & cls00Regional.String_Filter(refType) & "'")
            If RowCount(dsHeader) > 0 Then
                code = Val(GetDsValue(dsHeader, "CODE"))
                If GetDsValue(dsHeader, "PostStatus").Equals("P") Then
                    Select Case pHeader
                        Case "m02Sales"
                            Call Global.Z02Sales.M02SALES_REVERSE(code, False)
                        Case "m02Payable"
                            Call Global.Z02Payable.m02Payable_Reverse(code, False)
                    End Select
                End If

                cls00Connection.UpdateData("DELETE FROM " & pDetail & " WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsHeader, "VoucherNumber")) & "'")
                cls00Connection.UpdateData("UPDATE " & pHeader & " SET PostStatus='V' WHERE CODE=" & code)
            End If
        End Using

        If action.Equals("U") Then
            If isAdvancedPayment Then
                Dim payable As mdl02Payable
                Dim payableVoucherNumber As String = ""
                If code = 0 Then
                    payable = New mdl02Payable(cls02Sales.InitSqlCode("m02Payable", "VoucherNumber", "StaffId", vpStaffId, vpConnStr))
                    payableVoucherNumber = cls00DocControl.DocControl_Add(vppPayableDefPrefix, vppDocWidthApin, calendarPeriod)
                Else
                    payable = mdl02Payable.GetPayable(code, vpConnStr)
                    payableVoucherNumber = payable.VoucherNumber
                End If

                payable.Create()
                payable.VoucherNumber = payableVoucherNumber
                payable.DocType = "APIN"
                payable.DocPrefix = vppPayableDefPrefix
                payable.SalesDate = paymentDate
                payable.CalendarPeriod = calendarPeriod
                payable.GlPeriod = cls00Regional.Period_Accounting(payable.CalendarPeriod, False, "")
                payable.ExchangeRate = detExRate
                payable.ReferenceOur = ""
                payable.ReferenceYour = ""
                payable.SourceRef = ""
                payable.Comments = "Deposit Payment from [" & voucherNumber & "] for [" & refType & "]"
                payable.ContactType = contactTypeAcc
                payable.CustCode = customerCodeAcc
                If vppPayvAdvancePaymentLedger <> "" Then
                    payable.LedgerCode = vppPayvAdvancePaymentLedger
                    payable.SubLedgerCode = vppPayvAdvancePaymentSubLedger
                End If
                Select Case payable.ContactType.ToUpper
                    Case "COMPANY"
                        payable.updateCompanyInfo(False)
                    Case "PERSON"
                        payable.updatePersonInfo()
                End Select
                payable.Currency = detCurrency
                payable.DocuID = voucherNumber
                payable.DocuType = "PAYV"
                payable.DocuCode = payvCode
                payable.DocuSubType = "DEPO"
                payable.DocuSubID = refType
                payable.Save(vpConnStr)

                Dim payableDet As New mdl02PayableDet(cls02Sales.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                payableDet.Create(payable.VoucherNumber, "DIST")
                payableDet.LedgerCode = detLedger
                payableDet.SubLedgerCode = detSubLedger
                payableDet.LedgerName = cls02COA.COA_LedgerName(payableDet.LedgerCode, payableDet.SubLedgerCode)
                payableDet.RefType = ""
                payableDet.CostCode = ""
                payableDet.Description = "Deposit Payment from [" & voucherNumber & "] for [" & refType & "]"
                payableDet.UnitBase = -detUnitBase
                payableDet.UnitOriginal = -detUnitOriginal
                payableDet.Quantity = 1
                payableDet.Currency = detCurrency
                payableDet.ExchangeRate = detExRate
                payableDet.ValueBase = payableDet.UnitBase * payableDet.Quantity
                payableDet.ValueOriginal = payableDet.UnitOriginal * payableDet.Quantity
                payableDet.TaxBase = payableDet.ValueBase
                payableDet.Gst = detGST
                payableDet.GstRate = detGSTRate
                payableDet.GstBase = -detGSTBase
                payableDet.GstOriginal = -detGSTOriginal
                payableDet.AppliedBase = payableDet.ValueBase + payableDet.GstBase
                payableDet.AppliedOriginal = payableDet.ValueOriginal + payableDet.GstOriginal

                payableDet.Save(vpConnStr)
                Call Global.Z02Payable.m02Payable_Update(payable.Code, False)

            Else
                Dim sales As mdl02Sales
                Dim salesVoucherNumber As String = ""
                If code = 0 Then
                    sales = New mdl02Sales(cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr))
                    salesVoucherNumber = cls00DocControl.DocControl_Add(vppSlsInvDebitPrefix, vppDocWidthArin, calendarPeriod)
                Else
                    sales = mdl02Sales.GetSales(code, vpConnStr)
                    salesVoucherNumber = sales.VoucherNumber
                End If

                sales.Create()
                sales.VoucherNumber = salesVoucherNumber
                sales.DocType = "ARDN"
                sales.DocPrefix = vppSlsInvDebitPrefix
                sales.SalesDate = paymentDate
                sales.CalendarPeriod = calendarPeriod
                sales.GlPeriod = cls00Regional.Period_Accounting(sales.CalendarPeriod, False, "")
                sales.Currency = detCurrency
                sales.ExchangeRate = detExRate
                sales.ReferenceOur = ""
                sales.ReferenceYour = ""
                sales.SOURCEREF = ""
                sales.Comments = "Deposit Payment from [" & voucherNumber & "] for [" & refType & "]"
                sales.ContactType = contactTypeAcc
                sales.CustCode = customerCodeAcc
                Select Case sales.ContactType.ToUpper
                    Case "COMPANY"
                        sales.updateCompanyInfo(False)
                    Case "PERSON"
                        sales.updatePersonInfo()
                End Select
                sales.DocuID = voucherNumber
                sales.DocuType = "PAYV"
                sales.DocuCode = payvCode
                sales.DocuSubType = "DEPO"
                sales.DocuSubID = refType
                sales.Save(vpConnStr)

                Dim salesDet As New mdl02SalesDet(cls02Sales.InitSqlCode("m02salesDet", "RefType", "StaffId", vpStaffId, vpConnStr))
                salesDet.Create(sales.VoucherNumber, "DIST")
                salesDet.LedgerCode = detLedger
                salesDet.SubLedgerCode = detSubLedger
                salesDet.LedgerName = cls02COA.COA_LedgerName(salesDet.LedgerCode, salesDet.SubLedgerCode)
                salesDet.RefType = ""
                salesDet.CostCode = ""
                salesDet.Description = "Deposit Payment from [" & voucherNumber & "] for [" & refType & "]"
                salesDet.UnitBase = detUnitBase
                salesDet.UnitOriginal = detUnitOriginal
                salesDet.Quantity = 1
                salesDet.Currency = detCurrency
                salesDet.ExchangeRate = detExRate
                salesDet.ValueBase = salesDet.UnitBase * salesDet.Quantity
                salesDet.ValueOriginal = salesDet.UnitOriginal * salesDet.Quantity
                salesDet.TaxBase = salesDet.ValueBase
                salesDet.Gst = detGST
                salesDet.GstRate = detGSTRate
                salesDet.GstBase = detGSTBase
                salesDet.GstOriginal = detGSTOriginal
                salesDet.AppliedBase = salesDet.ValueBase + salesDet.GstBase
                salesDet.AppliedOriginal = salesDet.ValueOriginal + salesDet.GstOriginal

                salesDet.Save(vpConnStr)
                Call Global.Z02Sales.M02SALES_UPDATE(sales.Code, False)
            End If
        End If

    End Sub

End Class
