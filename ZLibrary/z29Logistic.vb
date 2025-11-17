Public Class z29Logistic
    Public Function VehicleType_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        VehicleType_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",typeid) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 6) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            VehicleType_InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function m29ServiceChit_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        m29ServiceChit_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",ChitNo) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 15) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            m29ServiceChit_InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m29ServiceChit_RefNoExist(ByVal pRefNo As String) As Boolean
        Dim LSsql As String, LRs29ServiceChit As New DataSet
        m29ServiceChit_RefNoExist = False
        LSsql = "SELECT * FROM m29ServiceChit WHERE RefNo = '" & cls00Regional.String_Filter(pRefNo) & "' "
        LRs29ServiceChit = cls00Connection.getDataSet(LSsql)
        If RowCount(LRs29ServiceChit) > 0 Then
            m29ServiceChit_RefNoExist = True
        End If
        LRs29ServiceChit.Clear()
        LRs29ServiceChit.Dispose()
    End Function
    'finish
    Public Function m29serviceChit_ChitNo_Exist(ByVal vchitNo As String) As Boolean
        m29serviceChit_ChitNo_Exist = False
        Dim Rstemp As New DataSet
        Rstemp = cls00Connection.getDataSet("select * from m29serviceChit where chitNo='" & cls00Regional.String_Filter(vchitNo & "") & "'")
        If RowCount(Rstemp) > 0 Then
            m29serviceChit_ChitNo_Exist = True
        End If
        Rstemp.Clear()
        Rstemp.Dispose()
    End Function
    'finish
    Public Function m29BillSchOrdDet_ChitNo_Exist(ByVal vchitNo As String) As Boolean
        m29BillSchOrdDet_ChitNo_Exist = False
        Dim Rstemp As New DataSet
        Rstemp = cls00Connection.getDataSet("select * from m29BillSchOrdDet where ChitNo='" & cls00Regional.String_Filter(vchitNo) & "'")
        If RowCount(Rstemp) > 0 Then
            m29BillSchOrdDet_ChitNo_Exist = True
        End If
        Rstemp.Clear()
        Rstemp.Dispose()
    End Function
    'finish
    Sub ServiceChit_Sales_Header_Insert(ByRef vVoucherNumber As String, ByVal vDocType As String, ByVal vDocPrefix As String, ByVal vSalesDate As String, _
                        ByVal vCalendarPeriod As String, ByVal vGlPeriod As String, ByVal vPostStatus As String, ByVal vGlStatus As String, ByVal vPaidStatus As String, _
                        ByVal vReferenceOur As String, ByVal vReferenceYour As String, ByVal vProject As String, ByVal vTerms As String, ByVal vTermsDay As Double, _
                        ByVal vContactType As String, ByVal vCustCode As String, ByVal vSupportCode As String, _
                        ByVal vCustAttention As String, ByVal vCustName As String, ByVal vCustAddBlock As String, ByVal vCustAddNos As String, ByVal vCustAddFloor As String, _
                        ByVal vCustAddUnit As String, ByVal vCustAddBuilding As String, ByVal vCustAddress1 As String, ByVal vCustAddStreet As String, ByVal vCustAddPostal As String, _
                        ByVal vCustAddCity As String, ByVal vCustAddState As String, ByVal vCustAddCountry As String, ByVal vCustTelephone As String, ByVal vCustFax As String, ByVal vPoNo As String, ByVal vCurrency As String, _
                        ByVal vExchangeRate As Double, ByVal vValueBase As Double, ByVal vValueOriginal As Double, ByVal vGSTBase As Double, ByVal vGSTOriginal As Double, _
                        ByVal vAppliedBase As Double, ByVal vAppliedOriginal As Double, ByVal vPaidOriginal As Double, ByVal vPaidBase As Double, ByVal vCreditBase As Double, _
                        ByVal vCreditOriginal As Double, ByVal vReceiptbase As Double, ByVal vReceiptOriginal As Double, ByVal vBalanceBase As Double, ByVal vBalanceOriginal As Double, _
                        ByVal vExchangePL As Double, ByVal vLedgerCode As String, ByVal vSubLedgerCode As String, ByVal vSequenceMax As Double, _
                        ByVal vSequenceJump As Double, ByVal vComments As String, ByVal vStaffCode As String, ByVal vStaffID As String, _
                        ByVal vGstInclusive As Integer, ByVal vGst As String, ByVal vGstRate As Double)

        Dim PrefixCompany() As String, vCompanyNo As String = ""
        PrefixCompany = Split(vCustCode, ":", -1, 0)

        'Retrive for the company no connection info
        Dim vSqlConStr As String = vpConnStr
        If PrefixCompany(0) <> "" Then
            vSqlConStr = cls00Connection.setConnStrReturn(vpSqlServer, PrefixCompany(0))
            If vSqlConStr = "" Then vSqlConStr = vpConnStr
        End If


        If vVoucherNumber = "" Then
            vVoucherNumber = cls00DocControl.DocControl_Add(vDocPrefix, vppDocWidthArin, vCalendarPeriod)
        End If

        Dim insert As String = "insert into m02Sales (VoucherNumber,SystemPrefix,DocType,DocPrefix,Salesdate,CalendarPeriod," & _
                                            "GlPeriod,PostStatus,GlStatus,PaidStatus,ReferenceOur,ReferenceYour,Project,Terms," & _
                                            "TermsDay,DueDate,ContactType,CustCode,SupportCode,CustAttention,CustName," & _
                                            "CustAddBlock,CustAddNos,CustAddFloor,CustAddUnit,CustAddBuilding,CustAddress1," & _
                                            "CustAddStreet,CustAddPostal,CustAddCity,CustAddState,CustAddCountry,CustTelephone,CustFax," & _
                                            "PoNo,Currency,ExchangeRate,ValueBase,ValueOriginal,GSTBase,GSTOriginal,AppliedBase," & _
                                            "AppliedOriginal,PaidOriginal,PaidBase,CreditBase,CreditOriginal,ReceiptBase,ReceiptOriginal," & _
                                            "BalanceBase,BalanceOriginal,ExchangePL,ledgercode,subledgercode,SequenceMax,SequenceJump," & _
                                            "Comments,StaffCode,staffid,gst,GstRate)values(" & _
                                            "'" & cls00Regional.String_Filter(vVoucherNumber) & "',1," & _
                                            "'" & cls00Regional.String_Filter(vDocType) & "'," & _
                                            "'" & cls00Regional.String_Filter(vDocPrefix) & "'," & _
                                            "convert(datetime,'" & cls00Regional.String_Filter(vSalesDate) & "',103)," & _
                                            "'" & cls00Regional.String_Filter(vCalendarPeriod) & "'," & _
                                            "'" & cls00Regional.String_Filter(vGlPeriod) & "'," & _
                                            "'" & cls00Regional.String_Filter(vPostStatus) & "'," & _
                                            "'" & cls00Regional.String_Filter(vGlStatus) & "'," & _
                                            "'" & cls00Regional.String_Filter(vPaidStatus) & "'," & _
                                            "'" & cls00Regional.String_Filter(vReferenceOur) & "'," & _
                                            "'" & cls00Regional.String_Filter(vReferenceYour) & "'," & _
                                            "'" & cls00Regional.String_Filter(vProject) & "'," & _
                                            "'" & cls00Regional.String_Filter(vTerms) & "'," & _
                                            "'" & cls00Regional.String_Filter(vTermsDay) & "'," & _
                                            "convert(datetime,'" & DateAdd(DateInterval.Day, vTermsDay, CDate(vSalesDate)) & "',103)," & _
                                            "'" & cls00Regional.String_Filter(vContactType) & "'," & _
                                            "'" & cls00Regional.String_Filter(vCustCode) & "'," & _
                                            "'" & cls00Regional.String_Filter(vSupportCode) & "'," & _
                                            "'" & cls00Regional.String_Filter(vCustAttention) & "'," & _
                                            "'" & cls00Regional.String_Filter(vCustName) & "'," & _
                                            "'" & cls00Regional.String_Filter(vCustAddBlock) & "'," & _
                                            "'" & cls00Regional.String_Filter(vCustAddNos) & "'," & _
                                            "'" & cls00Regional.String_Filter(vCustAddFloor) & "'," & _
                                            "'" & cls00Regional.String_Filter(vCustAddUnit) & "'," & _
                                             "'" & cls00Regional.String_Filter(vCustAddBuilding) & "'," & _
                                             "'" & cls00Regional.String_Filter(vCustAddress1) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCustAddStreet) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCustAddPostal) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCustAddCity) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCustAddState) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCustAddCountry) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCustTelephone) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCustFax) & "'," & _
                                              "'" & cls00Regional.String_Filter(vPoNo) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCurrency) & "'," & _
                                              "'" & cls00Regional.String_Filter(vExchangeRate) & "'," & _
                                              "'" & cls00Regional.String_Filter(vValueBase) & "'," & _
                                              "'" & cls00Regional.String_Filter(vValueOriginal) & "'," & _
                                              "'" & cls00Regional.String_Filter(vGSTBase) & "'," & _
                                              "'" & cls00Regional.String_Filter(vGSTOriginal) & "'," & _
                                              "'" & cls00Regional.String_Filter(vAppliedBase) & "'," & _
                                              "'" & cls00Regional.String_Filter(vAppliedOriginal) & "'," & _
                                              "'" & cls00Regional.String_Filter(vPaidOriginal) & "'," & _
                                              "'" & cls00Regional.String_Filter(vPaidBase) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCreditBase) & "'," & _
                                              "'" & cls00Regional.String_Filter(vCreditOriginal) & "'," & _
                                              "'" & cls00Regional.String_Filter(vReceiptbase) & "'," & _
                                              "'" & cls00Regional.String_Filter(vReceiptOriginal) & "'," & _
                                              "'" & cls00Regional.String_Filter(vBalanceBase) & "'," & _
                                              "'" & cls00Regional.String_Filter(vBalanceOriginal) & "'," & _
                                              "'" & cls00Regional.String_Filter(vExchangePL) & "'," & _
                                              "'" & cls00Regional.String_Filter(vLedgerCode) & "'," & _
                                              "'" & cls00Regional.String_Filter(vSubLedgerCode) & "'," & _
                                              "'" & cls00Regional.String_Filter(vSequenceMax) & "'," & _
                                              "'" & cls00Regional.String_Filter(vSequenceJump) & "'," & _
                                              "'" & cls00Regional.String_Filter(vComments) & "'," & _
                                              "'" & cls00Regional.String_Filter(vStaffCode) & "'," & _
                                              "'" & cls00Regional.String_Filter(UCase(vStaffID)) & "'," & _
                                              "'" & cls00Regional.String_Filter(vGst) & "'," & _
                                              "" & vGstRate & ")"
        cls00Connection.UpdateData(insert, vSqlConStr)

    End Sub
    'finish
    Sub ServiceChit_Sales_Detail_Insert(ByVal vVoucherNumber As String, ByVal vSubCode As String, ByVal vCustCode As String, ByVal vMainRefCode As String, ByVal vRefType As String, ByVal vCostCode As String, _
                        ByVal vItemCode As String, ByVal vSequence As String, ByVal vDescription As String, ByVal vCurrency As String, _
                        ByVal vQuantity As Decimal, ByVal vUnitMs As String, ByVal vExchangeRate As Decimal, ByVal vUnitOriginal As Decimal, _
                        ByVal vUnitBase As Decimal, ByVal vValueOriginal As Decimal, ByVal vValueBase As Decimal, ByVal vAppliedOriginal As Decimal, _
                        ByVal vAppliedBase As Decimal, ByVal vGstRate As Decimal, ByVal vGSTBase As Decimal, ByVal vGSTOriginal As Decimal, ByVal vTaxBase As Decimal, _
                        ByVal vLedgerCode As String, ByVal vSubLedgerCode As String, ByVal vLedgername As String, ByVal vComments As String, _
                        ByVal vGst As String, ByVal vGroupID As String, ByVal vGroupName As String, ByVal vItemSubCode As String, Optional SourceRefSQL As String = "")
        Try
            Dim PrefixCompany() As String, vCompanyNo As String = ""
            PrefixCompany = Split(vCustCode, ":", -1, 0)

            'Retrive for the company no connection info
            Dim vSqlConStr As String = vpConnStr
            If PrefixCompany(0) <> "" Then
                vSqlConStr = cls00Connection.setConnStrReturn(vpSqlServer, PrefixCompany(0))
                If vSqlConStr = "" Then vSqlConStr = vpConnStr
            End If

            Dim insert As String = "insert into m02Salesdet(SourceRefSQL,RefSqlCode,VoucherNumber,subcode,MainRefCode,REFTYPE,CostCode,ItemCode,Sequence," & _
                                                "Description,Currency,Quantity,UnitMs,ExchangeRate,UnitOriginal,UnitBase,ValueOriginal,ValueBase,AppliedOriginal," & _
                                                "AppliedBase,GstRate,GSTBase,GSTOriginal,TaxBase,ledgercode,subledgercode,Ledgername,Comments,gst,TrCode," & _
                                                "SubCat,DiscP, GroupID,GrpDetName,DetailID,VONumber, itemsubcode)values(" & _
                                               " '" & SourceRefSQL & "' ," & _
                                               " " & Val(SourceRefSQL) & " ," & _
                                               "'" & cls00Regional.String_Filter(vVoucherNumber) & "'," & _
                                               "'" & cls00Regional.String_Filter(vSubCode) & "'," & _
                                               "'" & cls00Regional.String_Filter(vMainRefCode) & "'," & _
                                               "'" & cls00Regional.String_Filter(vRefType) & "'," & _
                                               "'" & cls00Regional.String_Filter(vCostCode) & "'," & _
                                               "'" & cls00Regional.String_Filter(vItemCode) & "'," & _
                                               "'" & cls00Regional.String_Filter(vSequence) & "'," & _
                                               "'" & cls00Regional.String_Filter(vDescription) & "'," & _
                                               "'" & cls00Regional.String_Filter(vCurrency) & "'," & _
                                               "'" & cls00Regional.String_Filter(vQuantity) & "'," & _
                                               "'" & cls00Regional.String_Filter(vUnitMs) & "'," & _
                                               "'" & cls00Regional.String_Filter(vExchangeRate) & "'," & _
                                               "'" & cls00Regional.String_Filter(vUnitOriginal) & "'," & _
                                               "'" & cls00Regional.String_Filter(vUnitBase) & "'," & _
                                               "'" & cls00Regional.String_Filter(vValueOriginal) & "'," & _
                                               "'" & cls00Regional.String_Filter(vValueBase) & "'," & _
                                               "'" & cls00Regional.String_Filter(vAppliedOriginal) & "'," & _
                                               "'" & cls00Regional.String_Filter(vAppliedBase) & "'," & _
                                               "'" & cls00Regional.String_Filter(vGstRate) & "'," & _
                                               "'" & cls00Regional.String_Filter(vGSTBase) & "'," & _
                                               "'" & cls00Regional.String_Filter(vGSTOriginal) & "'," & _
                                               "'" & cls00Regional.String_Filter(vTaxBase) & "'," & _
                                               "'" & cls00Regional.String_Filter(vLedgerCode) & "'," & _
                                               "'" & cls00Regional.String_Filter(vSubLedgerCode) & "'," & _
                                               "'" & cls00Regional.String_Filter(vLedgername) & "'," & _
                                               "'" & cls00Regional.String_Filter(vComments) & "'," & _
                                               "'" & cls00Regional.String_Filter(vGst) & "'," & _
                                               "'',''," & _
                                               " 0," & _
                                               "'" & cls00Regional.String_Filter(vGroupID) & "'," & _
                                               "'" & cls00Regional.String_Filter(vGroupName) & "'," & _
                                               "'',''," & _
                                                "'" & cls00Regional.String_Filter(vItemSubCode) & "'" & _
                                                ")"
            '[CHRISTIAN] 20140218 ST201402-000144 Add vTaxType
            cls00Connection.UpdateData(insert, vSqlConStr)
        Catch ex As Exception
            MsgBox("<z29Logistics.ServiceChit_Sales_Detail_Insert> " & ex.Message)
        End Try
    End Sub

End Class
