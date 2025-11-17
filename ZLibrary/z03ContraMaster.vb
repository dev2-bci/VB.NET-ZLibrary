Option Explicit On
Imports System.Data.SqlClient
Imports ZSelection
Public Class z03ContraMaster
    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",ContType) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','COMPANY')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z03Person.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Dim vValueBase As Double, vDebitBase As Double, vCreditBase As Double
    'for PAYV APIN ARIN RECV
    Public Sub ContraModule_Update(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal i As Integer, ByVal Action As String, ByVal VMODULETYPE As String)
        Try
            vValueBase = Val(GetDsValue(vDsDetail, "ValueBase", i))
            If Action = "R" Then
                vValueBase = -vValueBase
            End If
            ' Check wether m03ContraMaster have already has the data (HAVE- UPDATE : DON'T HAVE- INSERT)
            Dim vDs03ContraModule As New DataSet
            vDs03ContraModule = cls00Connection.getDataSet("SELECT * FROM m03ContraMaster WHERE ContraRef = '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "RefType", i)) & "' and CostCode= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "CostCode", i)) & "' and ContraLedger= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "LedgerCode", i)) & "'", vpConnStr)

            If RowCount(vDs03ContraModule) > 0 Then
                Select Case UCase(VMODULETYPE)
                    Case "PAYV"
                        cls00Connection.UpdateData("Update m03ContraMaster set ItemCode='" & GetDsValue(vDsDetail, "ItemCode", i) & "',BehalfContType='" & GetDsValue(vDsHeader, "ContactTypeAcc") & "',BehalfContID='" & GetDsValue(vDsHeader, "CustomerCodeAcc") & "',ContraSubLedger='" & GetDsValue(vDsDetail, "SubLedgerCode", i) & "',PayvAmt=isnull(PayvAmt,0)+" & vValueBase & ",BalAmt=isnull(VendInvAmt,0)+isnull(PayvAmt,0)-isnull(SalesInvAmt,0)-isnull(RecvAmt,0)+isnull(JrnvAmt,0) WHERE ContraRef = '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "RefType", i)) & "' and CostCode= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "CostCode", i)) & "' and ContraLedger= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "LedgerCode", i)) & "'")
                    Case "APIN"
                        cls00Connection.UpdateData("Update m03ContraMaster set ItemCode='" & GetDsValue(vDsDetail, "ItemCode", i) & "',BehalfContType='" & GetDsValue(vDsHeader, "ContactType") & "',BehalfContID='" & GetDsValue(vDsHeader, "CustCode") & "',ContraSubLedger='" & GetDsValue(vDsDetail, "SubLedgerCode", i) & "',VendInvAmt=isnull(VendInvAmt,0)+" & vValueBase & ",BalAmt=isnull(VendInvAmt,0)+isnull(PayvAmt,0)-isnull(SalesInvAmt,0)-isnull(RecvAmt,0)+isnull(JrnvAmt,0) WHERE ContraRef = '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "RefType", i)) & "' and CostCode= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "CostCode", i)) & "' and ContraLedger= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "LedgerCode", i)) & "'")
                    Case "ARIN"
                        cls00Connection.UpdateData("Update m03ContraMaster set ItemCode='" & GetDsValue(vDsDetail, "ItemCode", i) & "',BehalfContType='" & GetDsValue(vDsHeader, "ContactType") & "',BehalfContID='" & GetDsValue(vDsHeader, "CustCode") & "',ContraSubLedger='" & GetDsValue(vDsDetail, "SubLedgerCode", i) & "',SalesInvAmt=isnull(SalesInvAmt,0)+" & vValueBase & ",BalAmt=isnull(VendInvAmt,0)+isnull(PayvAmt,0)-isnull(SalesInvAmt,0)-isnull(RecvAmt,0)+isnull(JrnvAmt,0) WHERE ContraRef = '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "RefType", i)) & "' and CostCode= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "CostCode", i)) & "' and ContraLedger= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "LedgerCode", i)) & "'")
                    Case "RECV"
                        cls00Connection.UpdateData("Update m03ContraMaster set ItemCode='" & GetDsValue(vDsDetail, "ItemCode", i) & "',BehalfContType='" & GetDsValue(vDsHeader, "ContactTypeAcc") & "',BehalfContID='" & GetDsValue(vDsHeader, "CustomerCodeAcc") & "',ContraSubLedger='" & GetDsValue(vDsDetail, "SubLedgerCode", i) & "',RecvAmt=isnull(RecvAmt,0)+" & vValueBase & ",BalAmt=isnull(VendInvAmt,0)+isnull(PayvAmt,0)-isnull(SalesInvAmt,0)-isnull(RecvAmt,0)+isnull(JrnvAmt,0) WHERE ContraRef = '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "RefType", i)) & "' and CostCode= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "CostCode", i)) & "' and ContraLedger= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "LedgerCode", i)) & "'")

                End Select
            Else
                Dim vSalesInvAmt As Double = 0, vRecvAmt As Double = 0, vVendInvAmt As Double = 0, vPayvAmt As Double = 0, vJrnvAmt As Double = 0, vBalAmt As Double = 0
                vSalesInvAmt = Val(GetDsValue(vDs03ContraModule, "SalesInvAmt"))
                vRecvAmt = Val(GetDsValue(vDs03ContraModule, "RecvAmt"))
                vVendInvAmt = Val(GetDsValue(vDs03ContraModule, "VendInvAmt"))
                vPayvAmt = Val(GetDsValue(vDs03ContraModule, "PayvAmt"))
                vJrnvAmt = Val(GetDsValue(vDs03ContraModule, "JrnvAmt"))
                vBalAmt = Val(GetDsValue(vDs03ContraModule, "BalAmt"))
                Select Case UCase(VMODULETYPE)
                    Case "PAYV"
                        cls00Connection.UpdateData("Insert into m03ContraMaster(ContraRef,CostCode,ItemCode,BehalfContType,BehalfContID,ContraLedger,ContraSubLedger,SalesInvAmt,RecvAmt,VendInvAmt,PayvAmt,JrnvAmt,BalAmt) VALUES('" & GetDsValue(vDsDetail, "RefType", i) & "','" & GetDsValue(vDsDetail, "CostCode", i) & "','" & GetDsValue(vDsDetail, "ItemCode", i) & "','" & GetDsValue(vDsHeader, "ContactTypeAcc") & "','" & GetDsValue(vDsHeader, "CustomerCodeAcc") & "','" & GetDsValue(vDsDetail, "LedgerCode", i) & "','" & GetDsValue(vDsDetail, "SubLedgerCode", i) & "',0,0,0," & vPayvAmt + vValueBase & ",0," & vVendInvAmt + vPayvAmt - vSalesInvAmt - vRecvAmt + vJrnvAmt & ")", vpConnStr)
                    Case "APIN"
                        cls00Connection.UpdateData("Insert into m03ContraMaster(ContraRef,CostCode,ItemCode,BehalfContType,BehalfContID,ContraLedger,ContraSubLedger,SalesInvAmt,RecvAmt,VendInvAmt,PayvAmt,JrnvAmt,BalAmt) VALUES('" & GetDsValue(vDsDetail, "RefType", i) & "','" & GetDsValue(vDsDetail, "CostCode", i) & "','" & GetDsValue(vDsDetail, "ItemCode", i) & "','" & GetDsValue(vDsHeader, "ContactType") & "','" & GetDsValue(vDsHeader, "CustCode") & "','" & GetDsValue(vDsDetail, "LedgerCode", i) & "','" & GetDsValue(vDsDetail, "SubLedgerCode", i) & "',0,0," & vVendInvAmt + vValueBase & ",0,0," & vVendInvAmt + vPayvAmt - vSalesInvAmt - vRecvAmt + vJrnvAmt & ")", vpConnStr)
                    Case "ARIN"
                        cls00Connection.UpdateData("Insert into m03ContraMaster(ContraRef,CostCode,ItemCode,BehalfContType,BehalfContID,ContraLedger,ContraSubLedger,SalesInvAmt,RecvAmt,VendInvAmt,PayvAmt,JrnvAmt,BalAmt) VALUES('" & GetDsValue(vDsDetail, "RefType", i) & "','" & GetDsValue(vDsDetail, "CostCode", i) & "','" & GetDsValue(vDsDetail, "ItemCode", i) & "','" & GetDsValue(vDsHeader, "ContactType") & "','" & GetDsValue(vDsHeader, "CustCode") & "','" & GetDsValue(vDsDetail, "LedgerCode", i) & "','" & GetDsValue(vDsDetail, "SubLedgerCode", i) & "'," & vSalesInvAmt + vValueBase & ",0,0,0,0," & vVendInvAmt + vPayvAmt - vSalesInvAmt - vRecvAmt + vJrnvAmt & ")", vpConnStr)
                    Case "RECV"
                        cls00Connection.UpdateData("Insert into m03ContraMaster(ContraRef,CostCode,ItemCode,BehalfContType,BehalfContID,ContraLedger,ContraSubLedger,SalesInvAmt,RecvAmt,VendInvAmt,PayvAmt,JrnvAmt,BalAmt) VALUES('" & GetDsValue(vDsDetail, "RefType", i) & "','" & GetDsValue(vDsDetail, "CostCode", i) & "','" & GetDsValue(vDsDetail, "ItemCode", i) & "','" & GetDsValue(vDsHeader, "ContactTypeAcc") & "','" & GetDsValue(vDsHeader, "CustomerCodeAcc") & "','" & GetDsValue(vDsDetail, "LedgerCode", i) & "','" & GetDsValue(vDsDetail, "SubLedgerCode", i) & "',0, " & vRecvAmt + vValueBase & ",0,0,0," & vVendInvAmt + vPayvAmt - vSalesInvAmt - vRecvAmt + vJrnvAmt & ")", vpConnStr)

                End Select
                vDs03ContraModule.Clear()
                vDs03ContraModule.Dispose()
            End If
            cls00Connection.UpdateData("Update m03ContraMaster set BalAmt=(isnull(VendInvAmt,0)+isnull(PayvAmt,0)-isnull(SalesInvAmt,0)-isnull(RecvAmt,0)+isnull(JrnvAmt,0)) WHERE ContraRef = '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "RefType", i)) & "' and CostCode= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "CostCode", i)) & "' and ContraLedger= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "LedgerCode", i)) & "'")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'for Jrnv only!
    Public Sub ContraModule_Update4Jrnv(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal i As Integer, ByVal Action As String, ByVal VMODULETYPE As String)
        Try
            vDebitBase = Val(GetDsValue(vDsDetail, "DebitBase", i))
            vCreditBase = Val(GetDsValue(vDsDetail, "CreditBase", i))
            Dim vValue As Double = vDebitBase - vCreditBase
            If Action = "R" Then
                vValue = -vValue
            End If
            ' Check wether m03ContraMaster have already has the data (HAVE- UPDATE : DON'T HAVE- INSERT)
            Dim vDs03ContraModule As New DataSet
            vDs03ContraModule = cls00Connection.getDataSet("SELECT * FROM m03ContraMaster WHERE ContraRef = '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "RefType", i)) & "' and CostCode= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "CostCode", i)) & "' and ContraLedger= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "LedgerCode", i)) & "'", vpConnStr)

            If RowCount(vDs03ContraModule) > 0 Then
                Select Case UCase(VMODULETYPE)
                    Case "JRNV"
                        cls00Connection.UpdateData("Update m03ContraMaster set ItemCode='" & GetDsValue(vDsDetail, "ItemCode", i) & "',BehalfContType='" & GetDsValue(vDsDetail, "ContactType", i) & "',BehalfContID='" & GetDsValue(vDsDetail, "CustCode", i) & "',ContraSubLedger='" & GetDsValue(vDsDetail, "LedgerCode", i) & "',JrnvAmt=isnull(JrnvAmt,0)+'" & vValue & "',BalAmt=isnull(VendInvAmt,0)+isnull(PayvAmt,0)-isnull(SalesInvAmt,0)-isnull(RecvAmt,0)+isnull(JrnvAmt,0) WHERE ContraRef = '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "RefType", i)) & "' and CostCode= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "CostCode", i)) & "' and ContraLedger= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "LedgerCode", i)) & "'")
                End Select
            Else
                Dim vSalesInvAmt As Double = 0, vRecvAmt As Double = 0, vVendInvAmt As Double = 0, vPayvAmt As Double = 0, vJrnvAmt As Double = 0, vBalAmt As Double = 0
                vSalesInvAmt = Val(GetDsValue(vDs03ContraModule, "SalesInvAmt"))
                vRecvAmt = Val(GetDsValue(vDs03ContraModule, "RecvAmt"))
                vVendInvAmt = Val(GetDsValue(vDs03ContraModule, "VendInvAmt"))
                vPayvAmt = Val(GetDsValue(vDs03ContraModule, "PayvAmt"))
                vJrnvAmt = Val(GetDsValue(vDs03ContraModule, "JrnvAmt"))
                vBalAmt = Val(GetDsValue(vDs03ContraModule, "BalAmt"))
                Select Case UCase(VMODULETYPE)
                    Case "JRNV"
                        cls00Connection.UpdateData("Insert into m03ContraMaster(ContraRef,CostCode,ItemCode,BehalfContType,BehalfContID,ContraLedger,ContraSubLedger,SalesInvAmt,RecvAmt,VendInvAmt,PayvAmt,JrnvAmt,BalAmt) VALUES('" & GetDsValue(vDsDetail, "RefType", i) & "','" & GetDsValue(vDsDetail, "CostCode", i) & "','" & GetDsValue(vDsDetail, "ItemCode", i) & "','" & GetDsValue(vDsDetail, "ContactType", i) & "','" & GetDsValue(vDsDetail, "CustCode", i) & "','" & GetDsValue(vDsDetail, "LedgerCode", i) & "','" & GetDsValue(vDsDetail, "SubLedgerCode", i) & "',0,0,0,0," & vJrnvAmt & "+" & GetDsValue(vDsDetail, "DebitBase", i) & " -" & GetDsValue(vDsDetail, "CreditBase", i) & "," & vVendInvAmt + vPayvAmt - vSalesInvAmt - vRecvAmt + vJrnvAmt & ")", vpConnStr)
                End Select
                vDs03ContraModule.Clear()
                vDs03ContraModule.Dispose()
            End If
            cls00Connection.UpdateData("Update m03ContraMaster set BalAmt=(isnull(VendInvAmt,0)+isnull(PayvAmt,0)-isnull(SalesInvAmt,0)-isnull(RecvAmt,0)+isnull(JrnvAmt,0)) WHERE ContraRef = '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "RefType", i)) & "' and CostCode= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "CostCode", i)) & "' and ContraLedger= '" & cls00Regional.String_Filter(GetDsValue(vDsDetail, "LedgerCode", i)) & "'")

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function pGetGstType(ByVal pVoucherNumber As String, ByVal pTable As String) As String
        pGetGstType = ""
        Try
            Dim table As String = pTable.ToUpper
            Dim Contacttype As String = ""
            Dim CustCode As String = ""

            Dim gst As String = ""
            Select Case table
                Case "M02SALES", "M02RECV"
                    gst = "SalesGst"
                    If table = "M02SALES" Then
                        Contacttype = cls00Common.pGetFiledValue(pTable, "ContactType", "VoucherNumber", pVoucherNumber, vpConnStr)
                        CustCode = cls00Common.pGetFiledValue(pTable, "CustCode", "VoucherNumber", pVoucherNumber, vpConnStr)
                    Else
                        Contacttype = cls00Common.pGetFiledValue(pTable, "ContactTypeAcc", "VoucherNumber", pVoucherNumber, vpConnStr)
                        CustCode = cls00Common.pGetFiledValue(pTable, "CustomerCodeAcc", "VoucherNumber", pVoucherNumber, vpConnStr)
                    End If
                Case "M02PAYABLE", "M02PAYV"
                    gst = "PurchaseGst"
                    If table = "M02PAYABLE" Then
                        Contacttype = cls00Common.pGetFiledValue(pTable, "ContactType", "VoucherNumber", pVoucherNumber, vpConnStr)
                        CustCode = cls00Common.pGetFiledValue(pTable, "CustCode", "VoucherNumber", pVoucherNumber, vpConnStr)
                    Else
                        Contacttype = cls00Common.pGetFiledValue(pTable, "ContactTypeAcc", "VoucherNumber", pVoucherNumber, vpConnStr)
                        CustCode = cls00Common.pGetFiledValue(pTable, "CustomerCodeAcc", "VoucherNumber", pVoucherNumber, vpConnStr)
                    End If
            End Select

            If Contacttype = "" Or Contacttype.ToUpper = "STAFF" Or CustCode = "" Then
                Using ds = cls00Connection.getDataSet("Select *  From m03ContactsSetup ")
                    If RowCount(ds) > 0 Then
                        Select Case Contacttype.ToUpper
                            Case "COMPANY"
                                If table = "M02SALES" Or table = "M02RECV" Then
                                    pGetGstType = GetDsValue(ds, "CompSalesGst")
                                Else
                                    pGetGstType = GetDsValue(ds, "CompPurchaseGst")
                                End If

                            Case "PERSON"
                                If table = "M02SALES" Or table = "M02RECV" Then
                                    pGetGstType = GetDsValue(ds, "SalesGSTType")
                                Else
                                    pGetGstType = GetDsValue(ds, "PurchaseGSTType")
                                End If
                        End Select
                    End If
                End Using
                Exit Function
            End If


            pGetGstType = cls00Common.pGetFiledValue("m03" & Contacttype, gst, "ID", CustCode, vpConnStr)

            If pGetGstType = "" Then
                Using ds = cls00Connection.getDataSet("Select *  From m03ContactsSetup ")
                    If RowCount(ds) > 0 Then
                        Select Case Contacttype.ToUpper
                            Case "COMPANY"
                                If table = "M02SALES" Or table = "M02RECV" Then
                                    pGetGstType = GetDsValue(ds, "CompSalesGst")
                                Else
                                    pGetGstType = GetDsValue(ds, "CompPurchaseGst")
                                End If

                            Case "PERSON"
                                If table = "M02SALES" Or table = "M02RECV" Then
                                    pGetGstType = GetDsValue(ds, "SalesGSTType")
                                Else
                                    pGetGstType = GetDsValue(ds, "PurchaseGSTType")
                                End If
                        End Select
                    End If
                End Using
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function


End Class
