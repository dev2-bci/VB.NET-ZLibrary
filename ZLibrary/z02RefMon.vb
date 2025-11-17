Imports ZLibrary
Imports ZSelection
Public Class z02RefMon
    'finish
    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0

        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ") VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ')"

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
    'finish
    Public Sub pRecalculateByCondition(ByVal pCondition As String, ByVal reftype As String, ByVal code As Integer)
        Try
            Dim vDsRecordset As New DataSet
            Dim vTransSum(2) As Double
            Dim vRefType As String

            vTransSum(0) = 0
            vTransSum(1) = 0
            vRefType = reftype

            vDsRecordset = cls00Connection.getDataSet("SELECT SUM(m02PayvDet.ValueBase) AS AppliedBaseSum, SUM(m02PayvDet.ValueOriginal) AS AppliedOriginalSum FROM m02Payv, m02PayvDet " & _
                    "WHERE m02PayvDet.RefType = '" & vRefType & "' AND m02PayvDet.SubCode = 'DIST' AND m02Payv.VoucherNumber = m02PayvDet.VoucherNumber " & _
                    Replace(Replace(pCondition, "TableHeader", "m02Payv"), "DocuDate", "PaymentDate"), vpConnStr)

            If vDsRecordset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!AppliedBaseSum) = False Then
                    vTransSum(0) = Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!AppliedBaseSum))
                End If
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!AppliedOriginalSum) = False Then
                    vTransSum(1) = Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!AppliedOriginalSum))
                End If
            End If
            vDsRecordset.Clear()
            vDsRecordset = cls00Connection.getDataSet("SELECT SUM(m02RecvDet.ValueBase) AS AppliedBaseSum, SUM(m02RecvDet.ValueOriginal) AS AppliedOriginalSum FROM m02Recv, m02RecvDet " & _
                    "WHERE m02RecvDet.RefType = '" & vRefType & "' AND m02RecvDet.SubCode = 'DIST' AND m02Recv.VoucherNumber = m02RecvDet.VoucherNumber " & _
                    Replace(Replace(pCondition, "TableHeader", "m02Recv"), "DocuDate", "ReceiptDate"), vpConnStr)

            If vDsRecordset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!AppliedBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) - Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!AppliedBaseSum))
                End If
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!AppliedOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) - Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!AppliedOriginalSum))
                End If
            End If

            vDsRecordset.Clear()
            vDsRecordset = cls00Connection.getDataSet("SELECT SUM(m02SalesDet.ValueBase) AS AppliedBaseSum, SUM(m02SalesDet.ValueOriginal) AS AppliedOriginalSum FROM m02Sales, m02SalesDet " & _
                    "WHERE m02SalesDet.RefType = '" & vRefType & "' AND m02SalesDet.SubCode = 'DIST' AND m02Sales.VoucherNumber = m02SalesDet.VoucherNumber " & _
                    Replace(Replace(pCondition, "TableHeader", "m02Sales"), "DocuDate", "SalesDate"), vpConnStr)

            If vDsRecordset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!AppliedBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) - Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!AppliedBaseSum))
                End If
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!AppliedOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) - Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!AppliedOriginalSum))
                End If
            End If

            vDsRecordset.Clear()
            vDsRecordset = cls00Connection.getDataSet("SELECT SUM(m02PayableDet.ValueBase) AS AppliedBaseSum, SUM(m02PayableDet.ValueOriginal) AS AppliedOriginalSum FROM m02Payable, m02PayableDet " & _
                    "WHERE m02PayableDet.RefType = '" & vRefType & "' AND m02PayableDet.SubCode = 'DIST' AND m02Payable.VoucherNumber = m02PayableDet.VoucherNumber " & _
                    Replace(Replace(pCondition, "TableHeader", "m02Payable"), "DocuDate", "SalesDate"), vpConnStr)

            If vDsRecordset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!AppliedBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) + Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!AppliedBaseSum))
                End If
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!AppliedOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) + Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!AppliedOriginalSum))
                End If
            End If

            vDsRecordset.Clear()
            vDsRecordset = cls00Connection.getDataSet("SELECT SUM(m02JrnvDet.CreditBase) AS CreditBaseSum, SUM(m02JrnvDet.CreditOriginal) AS CreditOriginalSum, SUM(m02JrnvDet.DebitBase) AS DebitBaseSum, SUM(m02JrnvDet.DebitOriginal) AS DebitOriginalSum FROM m02Jrnv, m02JrnvDet " & _
                    "WHERE m02JrnvDet.RefType = '" & vRefType & "' AND m02JrnvDet.Sub = 'DIST' AND m02Jrnv.VoucherNumber = m02JrnvDet.VoucherNumber " & _
                    Replace(Replace(pCondition, "TableHeader", "m02Jrnv"), "DocuDate", "JournalDate"), vpConnStr)

            If vDsRecordset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!CreditBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) - Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!CreditBaseSum))
                End If
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!CreditOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) - Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!CreditOriginalSum))
                End If

                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!DebitBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) + Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!DebitBaseSum))
                End If
                If IsDBNull(vDsRecordset.Tables(0).Rows(0)!DebitOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) + Val(cls00Regional.Nothing_toString(vDsRecordset.Tables(0).Rows(0)!DebitOriginalSum))
                End If
            End If

            vDsRecordset.Clear()
            vDsRecordset.Dispose()

            If cls00Connection.UpdateData("update m02refmonitor set TransBase=" & vTransSum(0) & ",TransOriginal=" & vTransSum(1) & ",LedgerBase=SetupBase+" & vTransSum(0) & ",LedgerOriginal=SetupOriginal+" & vTransSum(1) & " where code=" & code & " ", vpConnStr) = False Then
                MsgBox("Recalculate Error!")
            End If

        Catch ex As Exception
            MsgBox("<z02RefMon.pRecalculateByCondition> " & ex.Message)
        End Try
    End Sub
    'finish
    Function RefMon_Recalculate(ByVal vRefType As String) As Object
        Try
            Dim vDsDataset As New DataSet
            Dim vTransSum(2) As Double

            vTransSum(0) = 0
            vTransSum(1) = 0

            'Use ValueBase Instead of AppliedBase to exclude GST
            'Task No. ST200508-000180

            vDsDataset = cls00Connection.getDataSet("SELECT SUM(m02PayvDet.ValueBase) AS AppliedBaseSum, SUM(m02PayvDet.ValueOriginal) AS AppliedOriginalSum FROM m02Payv, m02PayvDet WHERE m02PayvDet.RefType = '" & vRefType & "' AND m02PayvDet.SubCode = 'DIST' AND m02Payv.VoucherNumber = m02PayvDet.VoucherNumber AND m02Payv.PostStatus = 'P'", vpConnStr)
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!AppliedBaseSum) = False Then
                    vTransSum(0) = Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!AppliedBaseSum))
                End If
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!AppliedOriginalSum) = False Then
                    vTransSum(1) = Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!AppliedOriginalSum))
                End If
            End If

            vDsDataset.Clear()
            vDsDataset = cls00Connection.getDataSet("SELECT SUM(m02RecvDet.ValueBase) AS AppliedBaseSum, SUM(m02RecvDet.ValueOriginal) AS AppliedOriginalSum FROM m02Recv, m02RecvDet WHERE m02RecvDet.RefType = '" & vRefType & "' AND m02RecvDet.SubCode = 'DIST' AND m02Recv.VoucherNumber = m02RecvDet.VoucherNumber AND m02Recv.PostStatus = 'P'", vpConnStr)
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!AppliedBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) - Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!AppliedBaseSum))
                End If
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!AppliedOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) - Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!AppliedOriginalSum))
                End If
            End If

            vDsDataset.Clear()
            vDsDataset = cls00Connection.getDataSet("SELECT SUM(m02SalesDet.ValueBase) AS AppliedBaseSum, SUM(m02SalesDet.ValueOriginal) AS AppliedOriginalSum FROM m02Sales, m02SalesDet WHERE m02SalesDet.RefType = '" & vRefType & "' AND m02SalesDet.SubCode = 'DIST' AND m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P'", vpConnStr)
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!AppliedBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) - Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!AppliedBaseSum))
                End If
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!AppliedOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) - Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!AppliedOriginalSum))
                End If
            End If

            vDsDataset.Clear()
            vDsDataset = cls00Connection.getDataSet("SELECT SUM(m02PayableDet.ValueBase) AS AppliedBaseSum, SUM(m02PayableDet.ValueOriginal) AS AppliedOriginalSum FROM m02Payable, m02PayableDet WHERE m02PayableDet.RefType = '" & vRefType & "' AND m02PayableDet.SubCode = 'DIST' AND m02Payable.VoucherNumber = m02PayableDet.VoucherNumber AND m02Payable.PostStatus = 'P'", vpConnStr)
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!AppliedBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) + Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!AppliedBaseSum))
                End If
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!AppliedOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) + Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!AppliedOriginalSum))
                End If
            End If

            vDsDataset.Clear()
            vDsDataset = cls00Connection.getDataSet("SELECT SUM(m02JrnvDet.CreditBase) AS CreditBaseSum, SUM(m02JrnvDet.CreditOriginal) AS CreditOriginalSum, SUM(m02JrnvDet.DebitBase) AS DebitBaseSum, SUM(m02JrnvDet.DebitOriginal) AS DebitOriginalSum FROM m02Jrnv, m02JrnvDet WHERE m02JrnvDet.RefType = '" & vRefType & "' AND m02JrnvDet.Sub = 'DIST' AND m02Jrnv.VoucherNumber = m02JrnvDet.VoucherNumber AND m02Jrnv.PostStatus = 'P'", vpConnStr)
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!CreditBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) - Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!CreditBaseSum))
                End If
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!CreditOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) - Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!CreditOriginalSum))
                End If

                If IsDBNull(vDsDataset.Tables(0).Rows(0)!DebitBaseSum) = False Then
                    vTransSum(0) = vTransSum(0) + Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!DebitBaseSum))
                End If
                If IsDBNull(vDsDataset.Tables(0).Rows(0)!DebitOriginalSum) = False Then
                    vTransSum(1) = vTransSum(1) + Val(cls00Regional.Nothing_toString(vDsDataset.Tables(0).Rows(0)!DebitOriginalSum))
                End If
            End If

            vDsDataset.Clear()
            vDsDataset.Dispose()
            RefMon_Recalculate = vTransSum
        Catch ex As Exception
            MsgBox("<z02RefMon.RefMon_Recalculate> " & ex.Message)
            RefMon_Recalculate = Nothing
        End Try
    End Function
    'finish
    Sub RefMon_Rebuild(ByVal vRefType As String, Optional ByVal pPrompt As Boolean = True)
        Try
            Dim vDsDataset As New DataSet
            Dim vRsStr As String
            Dim vBalanceBase As Double
            Dim vBalanceOriginal As Double
            Dim Datestr As String = " null "
            Dim f00Prompt As New f00Prompt
            f00Prompt.btnYes.Visible = False
            f00Prompt.btnNo.Visible = False
            f00Prompt.lblDesc.Text = ""
            f00Prompt.Text = ""
            If pPrompt Then f00Prompt.Show()
            f00Prompt.Refresh()
            cls00Connection.UpdateData("DELETE FROM m02RefMonitorTrans WHERE StaffId = '" & vpStaffId & "' AND RefType = '" & vRefType & "'", vpConnStr)
            '[/jiancheng] 20130316 ST201303-000065
            'vDsDataset = cls00Connection.getDataSet("SELECT m02Payv.PostStatus, m02Payv.GlStatus, m02Payv.PaymentDate, m02PayvDet.VoucherNumber, m02PayvDet.Description, m02PayvDet.AppliedBase, m02PayvDet.AppliedOriginal, m02PayvDet.ValueBase, m02PayvDet.ValueOriginal,m02PayvDet.Currency FROM m02Payv, m02PayvDet WHERE m02PayvDet.RefType = '" & cls00Regional.String_Filter(vRefType) & "' AND m02PayvDet.SubCode = 'DIST' AND m02Payv.VoucherNumber = m02PayvDet.VoucherNumber AND m02Payv.PostStatus = 'P'", vpConnStr)
            vDsDataset = cls00Connection.getDataSet("SELECT m02Payv.PostStatus, m02Payv.GlStatus, m02Payv.PaymentDate, m02PayvDet.VoucherNumber, m02PayvDet.Description, m02PayvDet.AppliedBase, m02PayvDet.AppliedOriginal, m02PayvDet.ValueBase, m02PayvDet.ValueOriginal,m02PayvDet.Currency FROM m02Payv, m02PayvDet WHERE m02PayvDet.RefType = '" & cls00Regional.String_Filter(vRefType) & "' AND m02PayvDet.SubCode<>'CONT' AND m02Payv.VoucherNumber = m02PayvDet.VoucherNumber AND m02Payv.PostStatus = 'P'", vpConnStr)
            '[jiancheng/] 20130316 ST201303-000065
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                For i = 0 To vDsDataset.Tables(0).Rows.Count - 1
                    f00Prompt.lblDesc.Text = "Processing PAYV........"
                    f00Prompt.Refresh()
                    With vDsDataset.Tables(0).Rows(i)
                        vRsStr = "INSERT INTO m02RefMonitorTrans (StaffId, RefType, PostStatus, GlStatus, TransRef, TransDate, TransDesc, DocType,  CreditOriginal, CreditBase, DebitOriginal, DebitBase, BalanceOriginal, BalanceBase,Currency ) VALUES "

                        If IsDate(cls00Regional.Nothing_toString(!PaymentDate)) = True Then
                            Datestr = " convert(datetime,'" & Left(cls00Regional.Nothing_toString(!PaymentDate), 10) & "',103) "
                        Else
                            Datestr = " null "
                        End If

                        vRsStr = vRsStr & "('" & vpStaffId & "', '" & vRefType & "', '" & cls00Regional.Nothing_toString(!PostStatus) & "', '" & cls00Regional.Nothing_toString(!GlStatus) & "', '" & cls00Regional.Nothing_toString(!VoucherNumber) & "'," & Datestr & ",'" & cls00Regional.String_Filter(Left(cls00Regional.Nothing_toString(!Description) & "", 100)) & "', 'DIST', "

                        If Trim$(vppGstRegNos) = "" Then
                            If Val(cls00Regional.Nothing_toString(!AppliedBase)) > 0 Then
                                vRsStr = vRsStr & "0, 0, " & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedOriginal))) & "," & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedBase))) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            Else
                                vRsStr = vRsStr & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedBase))) & ", 0, 0, 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            End If
                        Else
                            If Val(cls00Regional.Nothing_toString(!ValueBase)) > 0 Then
                                vRsStr = vRsStr & "0, 0, " & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueOriginal))) & "," & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueBase))) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            Else
                                vRsStr = vRsStr & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueBase))) & ", 0, 0, 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            End If
                        End If

                        If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then MsgBox("RefMon_Rebuild update  error")

                    End With
                Next i
            End If
            vDsDataset.Clear()
            '[/jiancheng] 20130316 ST201303-000065
            ' vDsDataset = cls00Connection.getDataSet("SELECT m02Recv.PostStatus, m02Recv.GlStatus, m02Recv.ReceiptDate, m02RecvDet.VoucherNumber, m02RecvDet.Description, m02RecvDet.AppliedBase, m02RecvDet.AppliedOriginal, m02RecvDet.ValueBase, m02RecvDet.ValueOriginal, m02RecvDet.Currency  FROM m02Recv, m02RecvDet WHERE m02RecvDet.RefType = '" & cls00Regional.String_Filter(vRefType) & "' AND m02RecvDet.SubCode = 'DIST' AND m02Recv.VoucherNumber = m02RecvDet.VoucherNumber AND m02Recv.PostStatus = 'P'", vpConnStr)
            vDsDataset = cls00Connection.getDataSet("SELECT m02Recv.PostStatus, m02Recv.GlStatus, m02Recv.ReceiptDate, m02RecvDet.VoucherNumber, m02RecvDet.Description, m02RecvDet.AppliedBase, m02RecvDet.AppliedOriginal, m02RecvDet.ValueBase, m02RecvDet.ValueOriginal, m02RecvDet.Currency  FROM m02Recv, m02RecvDet WHERE m02RecvDet.RefType = '" & cls00Regional.String_Filter(vRefType) & "' AND m02RecvDet.SubCode<>'CONT' AND m02Recv.VoucherNumber = m02RecvDet.VoucherNumber AND m02Recv.PostStatus = 'P'", vpConnStr)
            '[jiancheng/] 20130316 ST201303-000065
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                For i = 0 To vDsDataset.Tables(0).Rows.Count - 1
                    f00Prompt.lblDesc.Text = "Processing RECV........"
                    f00Prompt.Refresh()
                    With vDsDataset.Tables(0).Rows(i)
                        vRsStr = "INSERT INTO m02RefMonitorTrans (StaffId, RefType, PostStatus, GlStatus, TransRef, TransDate, TransDesc, DocType,  CreditOriginal, CreditBase, DebitOriginal, DebitBase, BalanceOriginal, BalanceBase, Currency ) VALUES "

                        If IsDate(cls00Regional.Nothing_toString(!ReceiptDate)) = True Then
                            Datestr = " convert(datetime,'" & Left(cls00Regional.Nothing_toString(!ReceiptDate), 10) & "',103) "
                        Else
                            Datestr = " null "
                        End If

                        vRsStr = vRsStr & "('" & vpStaffId & "', '" & vRefType & "', '" & cls00Regional.Nothing_toString(!PostStatus) & "', '" & cls00Regional.Nothing_toString(!GlStatus) & "', '" & cls00Regional.Nothing_toString(!VoucherNumber) & "'," & Datestr & ", '" & cls00Regional.String_Filter(Left(cls00Regional.Nothing_toString(!Description), 100)) & "', 'DIST', "
                        If Trim$(vppGstRegNos) = "" Then
                            If Val(cls00Regional.Nothing_toString(!AppliedBase)) > 0 Then
                                vRsStr = vRsStr & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedBase))) & ", 0, 0, 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            Else
                                vRsStr = vRsStr & "0, 0, " & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedOriginal))) & "," & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedBase))) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            End If
                        Else
                            If Val(cls00Regional.Nothing_toString(!ValueBase)) > 0 Then
                                vRsStr = vRsStr & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueBase))) & ", 0, 0, 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            Else
                                vRsStr = vRsStr & "0, 0, " & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueOriginal))) & "," & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueBase))) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            End If
                        End If
                        If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then MsgBox("RefMon_Rebuild update  error")
                    End With
                Next i
            End If
            vDsDataset.Clear()
            '[/jiancheng] 20130316 ST201303-000065
            ' vDsDataset = cls00Connection.getDataSet("SELECT m02Sales.PostStatus, m02Sales.GlStatus, m02Sales.SalesDate, m02Sales.CustCode, m02SalesDet.VoucherNumber, m02SalesDet.Description, m02SalesDet.AppliedBase, m02SalesDet.AppliedOriginal, m02SalesDet.ValueBase, m02SalesDet.ValueOriginal,  m02SalesDet.Currency   FROM m02Sales, m02SalesDet WHERE m02SalesDet.RefType = '" & vRefType & "' AND m02SalesDet.SubCode = 'DIST' AND m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P'", vpConnStr)
            vDsDataset = cls00Connection.getDataSet("SELECT m02Sales.PostStatus, m02Sales.GlStatus, m02Sales.SalesDate, m02Sales.CustCode, m02SalesDet.VoucherNumber, m02SalesDet.Description, m02SalesDet.AppliedBase, m02SalesDet.AppliedOriginal, m02SalesDet.ValueBase, m02SalesDet.ValueOriginal,  m02SalesDet.Currency   FROM m02Sales, m02SalesDet WHERE m02SalesDet.RefType = '" & vRefType & "' AND m02SalesDet.SubCode<>'CONT' AND m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P'", vpConnStr)
            '[jiancheng/] 20130316 ST201303-000065
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                For i = 0 To vDsDataset.Tables(0).Rows.Count - 1
                    f00Prompt.lblDesc.Text = "Processing ARIN........"
                    f00Prompt.Refresh()
                    With vDsDataset.Tables(0).Rows(i)
                        vRsStr = "INSERT INTO m02RefMonitorTrans (StaffId, RefType, PostStatus, GlStatus, TransRef, TransDate, TransDesc, DocType,  CreditOriginal, CreditBase, DebitOriginal, DebitBase, BalanceOriginal, BalanceBase, Currency ) VALUES "

                        If IsDate(cls00Regional.Nothing_toString(!Salesdate)) = True Then
                            Datestr = " convert(datetime,'" & Left(cls00Regional.Nothing_toString(!Salesdate), 10) & "',103) "
                        Else
                            Datestr = " null "
                        End If

                        vRsStr = vRsStr & "('" & vpStaffId & "', '" & vRefType & "', '" & cls00Regional.Nothing_toString(!PostStatus) & "', '" & cls00Regional.Nothing_toString(!GlStatus) & "', '" & cls00Regional.Nothing_toString(!VoucherNumber) & "'," & Datestr & ", '" & cls00Regional.String_Filter(Left(Trim$(cls00Regional.Nothing_toString(!CustCode) & cls00Regional.Nothing_toString(!Description)), 100)) & "', 'DIST', "

                        If Trim$(vppGstRegNos) = "" Then
                            If Val(cls00Regional.Nothing_toString(!AppliedBase)) > 0 Then
                                vRsStr = vRsStr & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedBase))) & ", 0, 0, 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            Else
                                vRsStr = vRsStr & "0, 0, " & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedOriginal))) & "," & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedBase))) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            End If
                        Else
                            If Val(cls00Regional.Nothing_toString(!ValueBase)) > 0 Then
                                vRsStr = vRsStr & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueBase))) & ", 0, 0, 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            Else
                                vRsStr = vRsStr & "0, 0, " & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueOriginal))) & "," & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueBase))) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            End If
                        End If
                        If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then MsgBox("RefMon_Rebuild update  error")
                    End With
                Next i
            End If
            vDsDataset.Clear()
            '[/jiancheng] 20130316 ST201303-000065
            'vDsDataset = cls00Connection.getDataSet("SELECT m02Payable.PostStatus, m02Payable.GlStatus, m02Payable.SalesDate, m02Payable.CustCode, m02Payable.ReferenceYour, m02PayableDet.VoucherNumber, m02PayableDet.Description, m02PayableDet.AppliedBase, m02PayableDet.AppliedOriginal, m02PayableDet.ValueBase, m02PayableDet.ValueOriginal,m02PayableDet.Currency FROM m02Payable, m02PayableDet WHERE m02PayableDet.RefType = '" & vRefType & "' AND m02PayableDet.SubCode = 'DIST' AND m02Payable.VoucherNumber = m02PayableDet.VoucherNumber AND m02Payable.PostStatus = 'P'", vpConnStr)
            vDsDataset = cls00Connection.getDataSet("SELECT m02Payable.PostStatus, m02Payable.GlStatus, m02Payable.SalesDate, m02Payable.CustCode, m02Payable.ReferenceYour, m02PayableDet.VoucherNumber, m02PayableDet.Description, m02PayableDet.AppliedBase, m02PayableDet.AppliedOriginal, m02PayableDet.ValueBase, m02PayableDet.ValueOriginal,m02PayableDet.Currency FROM m02Payable, m02PayableDet WHERE m02PayableDet.RefType = '" & vRefType & "' AND m02PayableDet.SubCode<>'CONT'  AND m02Payable.VoucherNumber = m02PayableDet.VoucherNumber AND m02Payable.PostStatus = 'P'", vpConnStr)
            '[jiancheng/] 20130316 ST201303-000065
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                For i = 0 To vDsDataset.Tables(0).Rows.Count - 1
                    f00Prompt.lblDesc.Text = "Processing APIN........"
                    f00Prompt.Refresh()
                    With vDsDataset.Tables(0).Rows(i)
                        vRsStr = "INSERT INTO m02RefMonitorTrans (StaffId, RefType, PostStatus, GlStatus, TransRef, TransDate, TransDesc, DocType,  CreditOriginal, CreditBase, DebitOriginal, DebitBase, BalanceOriginal, BalanceBase, Currency ) VALUES "

                        If IsDate(cls00Regional.Nothing_toString(!Salesdate)) = True Then
                            Datestr = " convert(datetime,'" & Left(cls00Regional.Nothing_toString(!Salesdate), 10) & "',103) "
                        Else
                            Datestr = " null "
                        End If

                        vRsStr = vRsStr & "('" & vpStaffId & "', '" & vRefType & "', '" & cls00Regional.Nothing_toString(!PostStatus) & "', '" & cls00Regional.Nothing_toString(!GlStatus) & "', '" & cls00Regional.Nothing_toString(!VoucherNumber) & "'," & Datestr & ",'" & cls00Regional.String_Filter(Left(Trim$(cls00Regional.Nothing_toString(!CustCode) & " " & cls00Regional.Nothing_toString(!ReferenceYour) & " " & cls00Regional.Nothing_toString(!Description)), 100)) & "', 'DIST', "
                        If Trim$(vppGstRegNos) = "" Then
                            If Val(cls00Regional.Nothing_toString(!AppliedBase)) > 0 Then
                                vRsStr = vRsStr & "0, 0, " & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedOriginal))) & "," & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedBase))) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            Else
                                vRsStr = vRsStr & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!AppliedBase))) & ", 0, 0, 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            End If
                        Else
                            If Val(cls00Regional.Nothing_toString(!ValueBase)) > 0 Then
                                vRsStr = vRsStr & "0, 0, " & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueOriginal))) & "," & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueBase))) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            Else
                                vRsStr = vRsStr & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!ValueBase))) & ", 0, 0, 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                            End If
                        End If
                        If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then MsgBox("RefMon_Rebuild update  error")
                    End With
                Next i
            End If
            vDsDataset.Clear()
            '[/jiancheng] 20130316 ST201303-000065
            'vDsDataset = cls00Connection.getDataSet("SELECT m02Jrnv.PostStatus, m02Jrnv.GlStatus, m02Jrnv.JournalDate, m02JrnvDet.VoucherNumber, m02JrnvDet.Description, m02JrnvDet.CreditBase, m02JrnvDet.DebitBase, m02JrnvDet.CreditOriginal, m02JrnvDet.DebitOriginal, m02JrnvDet.Currency FROM m02Jrnv, m02JrnvDet WHERE m02JrnvDet.RefType = '" & vRefType & "' AND m02JrnvDet.Sub = 'DIST' AND m02Jrnv.VoucherNumber = m02JrnvDet.VoucherNumber AND m02Jrnv.PostStatus = 'P'", vpConnStr)
            vDsDataset = cls00Connection.getDataSet("SELECT m02Jrnv.PostStatus, m02Jrnv.GlStatus, m02Jrnv.JournalDate, m02JrnvDet.VoucherNumber, m02JrnvDet.Description, m02JrnvDet.CreditBase, m02JrnvDet.DebitBase, m02JrnvDet.CreditOriginal, m02JrnvDet.DebitOriginal, m02JrnvDet.Currency FROM m02Jrnv, m02JrnvDet WHERE m02JrnvDet.RefType = '" & vRefType & "' AND m02JrnvDet.Sub<>'CONT' AND m02Jrnv.VoucherNumber = m02JrnvDet.VoucherNumber AND m02Jrnv.PostStatus = 'P'", vpConnStr)
            '[jiancheng/] 20130316 ST201303-000065
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                For i = 0 To vDsDataset.Tables(0).Rows.Count - 1
                    f00Prompt.lblDesc.Text = "Processing JRNV........"
                    f00Prompt.Refresh()
                    With vDsDataset.Tables(0).Rows(i)
                        vRsStr = "INSERT INTO m02RefMonitorTrans (StaffId, RefType, PostStatus, GlStatus, TransRef, TransDate, TransDesc, DocType,  CreditOriginal, CreditBase, DebitOriginal, DebitBase, BalanceOriginal, BalanceBase, Currency ) VALUES "

                        If IsDate(cls00Regional.Nothing_toString(!JournalDate)) = True Then
                            Datestr = " convert(datetime,'" & Left(cls00Regional.Nothing_toString(!JournalDate), 10) & "',103) "
                        Else
                            Datestr = " null "
                        End If
                        '[terry]st201206-122 Remove Math.Abs
                        'vRsStr = vRsStr & "('" & vpStaffId & "', '" & vRefType & "', '" & cls00Regional.Nothing_toString(!PostStatus) & "', '" & cls00Regional.Nothing_toString(!GlStatus) & "', '" & cls00Regional.Nothing_toString(!VoucherNumber) & "'," & Datestr & ", '" & cls00Regional.String_Filter(Left(cls00Regional.Nothing_toString(!Description), 100)) & "', 'DIST', " & Math.Abs(Val(cls00Regional.Nothing_toString(!CreditOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!CreditBase))) & "," & Math.Abs(Val(cls00Regional.Nothing_toString(!DebitOriginal))) & ", " & Math.Abs(Val(cls00Regional.Nothing_toString(!DebitBase))) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                        vRsStr = vRsStr & "('" & vpStaffId & "', '" & vRefType & "', '" & cls00Regional.Nothing_toString(!PostStatus) & "', '" & cls00Regional.Nothing_toString(!GlStatus) & "', '" & cls00Regional.Nothing_toString(!VoucherNumber) & "'," & Datestr & ", '" & cls00Regional.String_Filter(Left(cls00Regional.Nothing_toString(!Description), 100)) & "', 'DIST', " & Val(cls00Regional.Nothing_toString(!CreditOriginal)) & ", " & Val(cls00Regional.Nothing_toString(!CreditBase)) & "," & Val(cls00Regional.Nothing_toString(!DebitOriginal)) & ", " & Val(cls00Regional.Nothing_toString(!DebitBase)) & ", 0, 0, '" & cls00Regional.Nothing_toString(!Currency) & "')"
                        If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then MsgBox("RefMon_Rebuild update  error")
                    End With
                Next i
            End If
            vDsDataset.Clear()

            '[/CHENGWENKAI]ST201211-133 1019 22112012
            Dim SetupBase As Double, SetupOriginal As Double
            SetupBase = 0 : SetupOriginal = 0
            Dim RsOpenning As New DataSet
            RsOpenning = cls00Connection.getDataSet("SELECT SetupBase,SetupOriginal FROM m02RefMonitor where RefType='" & vRefType & "'")
            If RowCount(RsOpenning) > 0 Then
                SetupBase = Val(GetDsValue(RsOpenning, "SetupBase"))
                SetupOriginal = Val(GetDsValue(RsOpenning, "SetupOriginal"))
            End If
            RsOpenning.Clear()
            RsOpenning.Dispose()
            '[CHENGWENKAI/]ST201211-133 1019 22112012
            vBalanceBase = vBalanceBase + SetupBase
            vBalanceOriginal = vBalanceOriginal + SetupOriginal



            vDsDataset = cls00Connection.getDataSet("SELECT * FROM m02RefMonitorTrans WHERE StaffId = '" & vpStaffId & "' AND RefType = '" & vRefType & "' ORDER BY TransDate", vpConnStr)
            If vDsDataset.Tables(0).Rows.Count > 0 Then
                For i = 0 To vDsDataset.Tables(0).Rows.Count - 1
                    With vDsDataset.Tables(0).Rows(i)
                        '[/chengwenkai]ST201211-133
                        'vBalanceBase = vBalanceBase + Val(cls00Regional.Nothing_toString(!CreditBase)) - Val(cls00Regional.Nothing_toString(!DebitBase))
                        'vBalanceOriginal = vBalanceOriginal + Val(cls00Regional.Nothing_toString(!CreditOriginal)) - Val(cls00Regional.Nothing_toString(!DebitOriginal))
                        vBalanceBase = vBalanceBase + Val(cls00Regional.Nothing_toString(!DebitBase)) - Val(cls00Regional.Nothing_toString(!CreditBase))
                        vBalanceOriginal = vBalanceOriginal + Val(cls00Regional.Nothing_toString(!DebitOriginal)) - Val(cls00Regional.Nothing_toString(!CreditOriginal))
                        '[chengwenkai/]ST201211-133
                        If cls00Connection.UpdateData("update m02RefMonitorTrans set BalanceBase=" & vBalanceBase & ",BalanceOriginal=" & vBalanceOriginal & " where code=" & cls00Regional.Nothing_toString(!code) & "", vpConnStr) = False Then MsgBox("RefMon_Rebuild update  error")
                    End With
                Next i
            End If
            f00Prompt.Close()
            f00Prompt.Dispose()
            vDsDataset.Clear()
            vDsDataset.Dispose()
        Catch ex As Exception
            MsgBox("<z02RefMon.RefMon_Recalculate> " & ex.Message)
        End Try
    End Sub


    Function RefMon_Exists(ByVal vRefMon As String) As Boolean
        Try
            Dim vDs02Bank As New DataSet
            vDs02Bank = cls00Connection.getDataSet("SELECT * FROM m02RefMonitor " & " WHERE RefType = '" & cls00Regional.String_Filter(vRefMon) & "'", vpConnStr)

            If vDs02Bank.Tables(0).Rows.Count <= 0 Then
                RefMon_Exists = False
            Else
                RefMon_Exists = True
            End If
            vDs02Bank.Clear()
            vDs02Bank.Dispose()
        Catch ex As Exception
            MsgBox("<z02RefMon.RefMon_Exists> " & ex.Message)
            RefMon_Exists = False
        End Try
    End Function

    Function GetRefMon_Ledger(ByVal vRefMon As String) As String
        GetRefMon_Ledger = ""
        Try
            Dim vDs02Bank As New DataSet
            vDs02Bank = cls00Connection.getDataSet("SELECT * FROM m02RefMonitor " & " WHERE RefType = '" & cls00Regional.String_Filter(vRefMon) & "'", vpConnStr)

            If RowCount(vDs02Bank) > 0 Then
                GetRefMon_Ledger = GetDsValue(vDs02Bank, "LedgerCode")
            End If
            vDs02Bank.Clear()
            vDs02Bank.Dispose()
        Catch ex As Exception
            MsgBox("<z02RefMon.GetRefMon_Ledger> " & ex.Message)
        End Try
    End Function
End Class
