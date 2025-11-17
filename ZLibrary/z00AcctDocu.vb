Imports ZSelection
Public Enum HP_VOID_CHECK_STATUS
    CAN_VOID
    ACCT_GO_GL
    ACCT_HAVE_RECV_PAYV
    ACCT_HAVE_JRNV
    HP_HAVE_INST_SETT
End Enum
Public Class z00AcctDocu
    Public Function pGetVoidCheckStatus(vHP_AC As String) As List(Of HP_VOID_CHECK_STATUS) ' if HP_VOID_CHECK_STATUS.CAN_VOID Exists then list.Count only = 1
        Dim list As New List(Of HP_VOID_CHECK_STATUS)
        Dim HaveInstallmentOrSettlementNotAutoGen = "SELECT 1 from m02Recv A inner join m02RecvDet B on a.VoucherNumber = b.VoucherNumber where (SubCode ='HPHI' or SubCode='HPHS') AND A.PostStatus<>'v' and Isnull(A.DocuID,'')='' and Isnull(A.DocuCode,0)=0 and Isnull(A.DocuType,'')='' and B.RefType='" & vHP_AC & "'"
        Dim ds = cls00Connection.getDataSet(HaveInstallmentOrSettlementNotAutoGen)
        If RowCount(ds) > 0 Then
            list.Add(HP_VOID_CHECK_STATUS.HP_HAVE_INST_SETT)
        End If
        Dim BillingHadRecvAndPayableHadPayment = "SELECT 1 from m02Recv A inner join m02RecvDet B on a.VoucherNumber = b.VoucherNumber where SubCode ='ARIN' AND A.PostStatus<>'v' AND RefType in(SELECT VoucherNumber FROM m02Sales WHERE DocuID = '" & vHP_AC & "') 
                              Union All  
                              SELECT 1 from m02Payv A inner join m02PayvDet B on a.VoucherNumber = b.VoucherNumber where SubCode ='APIN' AND A.PostStatus<>'v' AND RefType in(SELECT VoucherNumber FROM m02payable WHERE DocuID = '" & vHP_AC & "')"
        ds.Clear()
        ds = cls00Connection.getDataSet(BillingHadRecvAndPayableHadPayment)
        If RowCount(ds) > 0 Then
            list.Add(HP_VOID_CHECK_STATUS.ACCT_HAVE_RECV_PAYV)
        End If

        Dim BillingHadJournal = "SELECT 1 from m02Jrnv A inner join m02JrnvDet B on a.VoucherNumber = b.VoucherNumber where A.PostStatus<>'v' AND RefType in(SELECT C.VoucherNumber FROM m02payable C join " & vpSqlDatabaseZW & ".dbo.HPMAST01 D on C.DocuID = D.HP_AC WHERE C.DocuID = '" & vHP_AC & "'  AND C.DocuType = 'HPMS' AND (D.IsNeedOffSet = 0 OR D.IsNeedOffSet is Null))"
        ds.Clear()
        ds = cls00Connection.getDataSet(BillingHadJournal)
        If RowCount(ds) > 0 Then
            list.Add(HP_VOID_CHECK_STATUS.ACCT_HAVE_JRNV)
        End If

        Dim Recv_Sql = "select 1 from m02Recv where PostStatus <>'V' AND DocuID='" & vHP_AC & "' and isnull(GlStatus,'O') = 'G'"

        Dim HadGoGL = "select 1 from m02Sales where PostStatus <>'V' AND DocuID='" & vHP_AC & "' and isnull(GlStatus,'O') = 'G'
                        UNION All
                        select 1 from m02Payable where PostStatus <>'V' AND DocuID='" & vHP_AC & "' and isnull(GlStatus,'O') = 'G'
                        UNION All
                        " & Recv_Sql & "
                        UNION All
                        select 1 from m02Payv where PostStatus <>'V' AND DocuID='" & vHP_AC & "' and isnull(GlStatus,'O') = 'G'
                        UNION All
                        select 1 from m02Jrnv where PostStatus <>'V' AND DocuID='" & vHP_AC & "' and isnull(GlStatus,'O') = 'G'"

        ds.Clear()
        ds = cls00Connection.getDataSet(HadGoGL)
        If RowCount(ds) > 0 Then
            list.Add(HP_VOID_CHECK_STATUS.ACCT_GO_GL)
        End If
        If list.Count = 0 Then
            list.Add(HP_VOID_CHECK_STATUS.CAN_VOID)
        End If
        Return list
    End Function
    Public Function pVoidHPMast(vHP_AC As String) As List(Of HP_VOID_CHECK_STATUS)
        Dim list As New List(Of HP_VOID_CHECK_STATUS)
        pVoidHPMast = list
        list = pGetVoidCheckStatus(vHP_AC)
        If list.Contains(HP_VOID_CHECK_STATUS.HP_HAVE_INST_SETT) Then
            If System.Windows.Forms.MessageBox.Show("WARNING: Already Received Intallment/Settlement, " & Chr(13) & "SHOULD reverse related Intallment/Settlement and Void manually. " & Chr(13) & "OR create offset Journal. " & Chr(13) & "Still want to continue?", "", System.Windows.Forms.MessageBoxButtons.OKCancel, System.Windows.Forms.MessageBoxIcon.Warning, System.Windows.Forms.MessageBoxDefaultButton.Button2) = System.Windows.Forms.DialogResult.Cancel Then
                Exit Function
            Else
                'list.Remove(HP_VOID_CHECK_STATUS.HP_HAVE_INST_SETT)
            End If
        End If
        If list.Contains(HP_VOID_CHECK_STATUS.ACCT_HAVE_RECV_PAYV) Then
            If System.Windows.Forms.MessageBox.Show("WARNING: Related Accounting Document Already have Receipt/Payment. " & Chr(13) & "SHOULD reverse related Receipt/Payment manually. " & Chr(13) & "OR create offset Jounal. " & Chr(13) & "Still want to continue?", "", System.Windows.Forms.MessageBoxButtons.OKCancel, System.Windows.Forms.MessageBoxIcon.Warning, System.Windows.Forms.MessageBoxDefaultButton.Button2) = System.Windows.Forms.DialogResult.Cancel Then
                Exit Function
            End If
        End If
        If list.Contains(HP_VOID_CHECK_STATUS.ACCT_GO_GL) Then
            If System.Windows.Forms.MessageBox.Show("WARNING: Related Accounting Document Already Go GL. " & Chr(13) & "SHOULD offset related accounting documents manually. " & Chr(13) & "Stilll want to Void?", "", System.Windows.Forms.MessageBoxButtons.OKCancel, System.Windows.Forms.MessageBoxIcon.Warning, System.Windows.Forms.MessageBoxDefaultButton.Button2) = System.Windows.Forms.DialogResult.Cancel Then
                Exit Function
            End If
        End If
        If list.Contains(HP_VOID_CHECK_STATUS.CAN_VOID) = True Then
            pReverse5DocByHPMS(vHP_AC)
            cls00Connection.UpdateDataZW("UPDATE HPMAST01 SET AC_STATUS = 'V' WHERE HP_AC = '" & vHP_AC & "' ")
        Else
            Dim f00AcctDocu As New f00AcctDocu
            f00AcctDocu.vDocuID = vHP_AC
            f00AcctDocu.vDocuType = z00ACCT_DOCUTYPE_BLOCK.Z00ACCT_DOCUTYPE.HPMS.ToString()
            f00AcctDocu.ShowDialog()
        End If
        pVoidHPMast = list
    End Function
    Private Function pReverse5DocByHPMS(vHP_Ac As String) As Boolean
        Dim vDocuKey As New z00DocuKey()
        vDocuKey.DocuType = z00ACCT_DOCUTYPE_BLOCK.Z00ACCT_DOCUTYPE.HPMS.ToString()
        vDocuKey.DocuID = vHP_Ac
        pReverse5DocByHPMS = False
        'Receipt
        Dim RecevSql = "SELECT A.Code from m02Recv A Where A.DocuID='" & vHP_Ac & "' And DocuType='HPMS' "
        Dim ds = cls00Connection.getDataSet(RecevSql)
        If RowCount(ds) > 0 Then
            For i = 0 To RowCount(ds) - 1
                Dim Code = Format2Value(GetDsValue(ds, "Code", i))
                Dim ReverseResult = False
                cls02Recv.m02Recv_Reverse(Code, False, ReverseResult, vDocuKey)
                If ReverseResult = True Then
                    cls00Connection.UpdateData("Update m02Recv Set Poststatus = 'V' where code = " & Code)
                End If
            Next
        End If
        'payment
        Dim PaymentSql = "SELECT A.Code from m02Payv A Where A.DocuID='" & vHP_Ac & "' And DocuType='HPMS' "
        ds.Clear()
        ds = cls00Connection.getDataSet(PaymentSql)
        If RowCount(ds) > 0 Then
            For i = 0 To RowCount(ds) - 1
                Dim Code = Format2Value(GetDsValue(ds, "Code", i))
                Dim ReverseResult = False
                Global.z02Payv.M02PAYV_REVERSE(Code, False, ReverseResult)
                If ReverseResult = True Then
                    cls00Connection.UpdateData("Update m02Payv Set Poststatus = 'V' where code = " & Code)
                End If
            Next
        End If
        'Journal
        Dim JrnvSql = "SELECT A.Code from m02jrnv A Where A.DocuID='" & vHP_Ac & "' And DocuType='HPMS' "
        ds.Clear()
        ds = cls00Connection.getDataSet(JrnvSql)
        If RowCount(ds) > 0 Then
            For i = 0 To RowCount(ds) - 1
                Dim Code = Format2Value(GetDsValue(ds, "Code", i))
                Dim ReverseResult = False
                ReverseResult = Global.z02Jrnv.m02Jrnv_Reverse(Code, False, vDocuKey)
                If ReverseResult = True Then
                    cls00Connection.UpdateData("Update m02jrnv Set Poststatus = 'V' where code = " & Code)
                End If
            Next
        End If
        If vpMod05129 = True Then
            JrnvSql = "SELECT A.Code from m02jrnv A inner join m02JrnvDet B on B.Vouchernumber=A.Vouchernumber 
                Where A.DocuID='' And A.DocuType='' and A.DocuSubType='SOA-OFFSET' 
                and B.Sub='ARIN'    
                and B.RefType in (select ar.Vouchernumber From m02Sales ar where ar.DocuId='" & vHP_Ac & "' and ar.DocuType='HPMS' and ar.DocuSubType='SOA-OFFSET')"
            ds.Clear()
            ds = cls00Connection.getDataSet(JrnvSql)
            For i = 0 To RowCount(ds) - 1
                Dim Code = Format2Value(GetDsValue(ds, "Code", i))
                Dim ReverseResult = False
                ReverseResult = Global.z02Jrnv.m02Jrnv_Reverse(Code, False, vDocuKey)
                If ReverseResult = True Then
                    cls00Connection.UpdateData("Update m02jrnv Set Poststatus = 'V' where code = " & Code)
                End If
            Next
        End If
        'Sales
        Dim SalesSql = "SELECT A.Code from m02Sales A Where A.DocuID='" & vHP_Ac & "' And DocuType='HPMS' "
        ds.Clear()
        ds = cls00Connection.getDataSet(SalesSql)
        If RowCount(ds) > 0 Then
            For i = 0 To RowCount(ds) - 1
                Dim Code = Format2Value(GetDsValue(ds, "Code", i))
                Dim ReverseResult = False
                Global.Z02Sales.M02SALES_REVERSE(Code, False, ReverseResult, vDocuKey)
                If ReverseResult = True Then
                    cls00Connection.UpdateData("Update m02Sales Set Poststatus = 'V' where code = " & Code)
                End If
            Next
        End If
        'Payable
        Dim PayableSql = "SELECT A.Code from m02payable A Where A.DocuID='" & vHP_Ac & "' And DocuType='HPMS' "
        ds.Clear()
        ds = cls00Connection.getDataSet(PayableSql)
        If RowCount(ds) > 0 Then
            For i = 0 To RowCount(ds) - 1
                Dim Code = Format2Value(GetDsValue(ds, "Code", i))
                Dim ReverseResult = False
                Global.Z02Payable.m02Payable_Reverse(Code, False, ReverseResult, vDocuKey)
                If ReverseResult = True Then
                    cls00Connection.UpdateData("Update m02payable Set Poststatus = 'V' where code = " & Code)
                End If
            Next
        End If
        pReverse5DocByHPMS = True
    End Function

    Public Function IsAccountsOperationBlock(DocuType As String, DocuSubTpye As String, DocuID As String, AcctType As String, AcctCode As String) As Boolean

        If AccountsBlockList.ContainsKey(DocuType) = True Then
            Dim SubTypeList = AccountsBlockList(DocuType)
            If SubTypeList.Count = 0 Then
                Return True
            ElseIf SubTypeList.Count > 0 Then
                If SubTypeList.Contains(DocuSubTpye) = True Then
                    Return True
                End If
            End If
        ElseIf DocuSubTpye.ToUpper = "SOA-OFFSET" Then
            Return True
        End If
        Return False
    End Function

    'Public Function pCheckAutoGenedSalesInvoiceIsReversable(vARNO As String) As Boolean
    '    pCheckAutoGenedSalesInvoiceIsReversable = False
    '    Dim Sql = "select 'RECV' as DType, A.Vouchernumber, A.GLStatus, A.Poststatus From m02Recv A Inner join m02RecvDet B on A.VoucherNumber=B.VoucherNumber Where A.Poststatus<>'V' And B.SubCode='ARIN' And B.RefType='" & vARNO & "' And isnull(A.DocuID,'')=''" 'DocuID is not empty means is AutoGen
    '    Dim ds = cls00Connection.getDataSet(Sql)
    '    If RowCount(ds) > 0 Then
    '        Exit Function
    '    End If
    '    Sql = "select 'JRNV' as DType, A.Vouchernumber, A.GLStatus, A.Poststatus From m02Jrnv A Inner join m02JrnvDet B on A.VoucherNumber=B.VoucherNumber Where A.Poststatus<>'V' And B.Sub='ARIN' And B.RefType='" & vARNO & "' And isnull(A.DocuID,'')=''" 'DocuID is not empty means is AutoGen
    '    ds.Clear()
    '    ds = cls00Connection.getDataSet(Sql)
    '    If RowCount(ds) > 0 Then
    '        Exit Function
    '    End If
    '    Sql = "select 'JRNV' as DType, A.Code, A.Vouchernumber, A.GLStatus, A.Poststatus, A.DocuID, A.DocuType From m02Jrnv A Inner join m02JrnvDet B on A.VoucherNumber=B.VoucherNumber Where A.Poststatus='P' And B.Sub='ARIN' And B.RefType='" & vARNO & "' And isnull(A.DocuID,'')<>'' " 'DocuID is not empty means is AutoGen
    '    Sql = Sql & " Union All select 'RECV' as DType, A.Code, A.Vouchernumber, A.GLStatus, A.Poststatus, A.DocuID, A.DocuType From m02Recv A Inner join m02RecvDet B on A.VoucherNumber=B.VoucherNumber Where A.Poststatus<>'P' And B.SubCode='ARIN' And B.RefType='" & vARNO & "' And isnull(A.DocuID,'')<>'' " 'DocuID is not empty means is AutoGen
    '    Sql = Sql & " Union All select 'ARIN' as DType, A.Code, A.Vouchernumber, A.GLStatus, A.Poststatus, A.DocuID, A.DocuType From m02Sales A Where A.Poststatus<>'P' And A.VoucherNumber='" & vARNO & "' "
    '    ds.Clear()
    '    ds = cls00Connection.getDataSet(Sql)
    '    If RowCount(ds) > 0 Then
    '        For i = 0 To RowCount(ds) - 1
    '            Dim vDocuKey As New z00DocuKey
    '            vDocuKey.DocuID = GetDsValue(ds, "DocuID", i)
    '            vDocuKey.DocuSubType = GetDsValue(ds, "DocuType", i)
    '            Dim GLStatus = GetDsValue(ds, "GLStatus", i)
    '            If GLStatus.ToUpper = "G" Then
    '                Exit Function
    '            End If
    '            Dim Type = GetDsValue(ds, "DType", i)
    '            Dim VoucherNo = GetDsValue(ds, "Vouchernumber", i)
    '            Dim Code = GetDsValue(ds, "Code", i)
    '            If Type = "JRNV" Then
    '                Dim ReverseResult = False
    '                ReverseResult = Global.z02Jrnv.m02Jrnv_Reverse(Code, False, vDocuKey)
    '                If ReverseResult = True Then
    '                    cls00Connection.UpdateData("Update m02jrnv Set Poststatus = 'V' where code = " & Code)
    '                Else
    '                    Exit Function
    '                End If
    '            End If
    '            If Type = "RECV" Then
    '                Dim ReverseResult = False
    '                cls02Recv.m02Recv_Reverse(Code, False, ReverseResult, vDocuKey)
    '                If ReverseResult = True Then
    '                    cls00Connection.UpdateData("Update m02Recv Set Poststatus = 'V' where code = " & Code)
    '                Else
    '                    Exit Function
    '                End If
    '            End If
    '        Next
    '    End If
    '    pCheckAutoGenedSalesInvoiceIsReversable = True
    'End Function
    'Public Function pCheckAutoGenedPayableInvoiceIsReversable(vAPNO As String) As Boolean
    '    pCheckAutoGenedPayableInvoiceIsReversable = False
    '    Dim Sql = "select 'RECV' as DType, A.Vouchernumber, A.GLStatus, A.Poststatus From m02Recv A Inner join m02RecvDet B on A.VoucherNumber=B.VoucherNumber Where A.Poststatus<>'V' And B.SubCode='APIN' And B.RefType='" & vAPNO & "' And isnull(A.DocuID,'')=''" 'DocuID is not empty means is AutoGen
    '    Dim ds = cls00Connection.getDataSet(Sql)
    '    If RowCount(ds) > 0 Then
    '        Exit Function
    '    End If
    '    Sql = "select 'JRNV' as DType, A.Vouchernumber, A.GLStatus, A.Poststatus From m02Jrnv A Inner join m02JrnvDet B on A.VoucherNumber=B.VoucherNumber Where A.Poststatus<>'V' And B.Sub='APIN' And B.RefType='" & vAPNO & "' And isnull(A.DocuID,'')=''" 'DocuID is not empty means is AutoGen
    '    ds.Clear()
    '    ds = cls00Connection.getDataSet(Sql)
    '    If RowCount(ds) > 0 Then
    '        Exit Function
    '    End If
    '    Sql = "select 'JRNV' as DType, A.Code, A.Vouchernumber, A.GLStatus, A.Poststatus, A.DocuID, A.DocuType From m02Jrnv A Inner join m02JrnvDet B on A.VoucherNumber=B.VoucherNumber Where A.Poststatus='P' And B.Sub='APIN' And B.RefType='" & vAPNO & "' And isnull(A.DocuID,'')<>'' " 'DocuID is not empty means is AutoGen
    '    Sql = Sql & " Union All select 'RECV' as DType, A.Code, A.Vouchernumber, A.GLStatus, A.Poststatus, A.DocuID, A.DocuType From m02Recv A Inner join m02RecvDet B on A.VoucherNumber=B.VoucherNumber Where A.Poststatus<>'P' And B.SubCode='APIN' And B.RefType='" & vAPNO & "' And isnull(A.DocuID,'')<>'' " 'DocuID is not empty means is AutoGen
    '    Sql = Sql & " Union All select 'ARIN' as DType, A.Code, A.Vouchernumber, A.GLStatus, A.Poststatus, A.DocuID, A.DocuType From m02Payable A Where A.Poststatus<>'P' And A.VoucherNumber='" & vAPNO & "' "
    '    ds.Clear()
    '    ds = cls00Connection.getDataSet(Sql)
    '    If RowCount(ds) > 0 Then
    '        For i = 0 To RowCount(ds) - 1
    '            Dim vDocuKey As New z00DocuKey
    '            vDocuKey.DocuID = GetDsValue(ds, "DocuID", i)
    '            vDocuKey.DocuSubType = GetDsValue(ds, "DocuType", i)
    '            Dim GLStatus = GetDsValue(ds, "GLStatus", i)
    '            If GLStatus.ToUpper = "G" Then
    '                Exit Function
    '            End If
    '            Dim Type = GetDsValue(ds, "DType", i)
    '            Dim VoucherNo = GetDsValue(ds, "Vouchernumber", i)
    '            Dim Code = GetDsValue(ds, "Code", i)
    '            If Type = "JRNV" Then
    '                Dim ReverseResult = False
    '                ReverseResult = Global.z02Jrnv.m02Jrnv_Reverse(Code, False, vDocuKey)
    '                If ReverseResult = True Then
    '                    cls00Connection.UpdateData("Update m02jrnv Set Poststatus = 'V' where code = " & Code)
    '                Else
    '                    Exit Function
    '                End If
    '            End If
    '            If Type = "RECV" Then
    '                Dim ReverseResult = False
    '                cls02Recv.m02Recv_Reverse(Code, False, ReverseResult, vDocuKey)
    '                If ReverseResult = True Then
    '                    cls00Connection.UpdateData("Update m02Recv Set Poststatus = 'V' where code = " & Code)
    '                Else
    '                    Exit Function
    '                End If
    '            End If
    '        Next
    '    End If
    '    pCheckAutoGenedPayableInvoiceIsReversable = True
    'End Function
End Class
