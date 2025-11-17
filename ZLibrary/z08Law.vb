Imports System.Data.SqlClient
Public Class z08Law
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
            dsTemp = cls00Connection.getDataSet("SELECT TransId FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!TransId.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05Law.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function m08Disb_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        m08Disb_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ", Code) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','" & New Random().Next & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT SQLCode FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            m08Disb_InitSqlCode = dsTemp.Tables(0).Rows(0)!SQLCode.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function m08Class_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        m08Class_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ", Class) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','" & Left(New Random().Next, 15) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            m08Class_InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.m08Class_InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function m08DisbCode_EXIST(ByVal Code As String) As Boolean
        m08DisbCode_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m08Disb where code = '" & cls00Regional.String_Filter(Code) & "'")
        If RowCount(ds) > 0 Then
            m08DisbCode_EXIST = True
        Else
            m08DisbCode_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m08Role_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        m08Role_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Module,Class,Role) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','" & Left(New Random().Next, 4) & "','" & Left(New Random().Next, 15) & "','" & Left(New Random().Next, 30) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            m08Role_InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.m08Class_InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function m08Events_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        m08Events_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Module,Class,Event) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','" & Left(New Random().Next, 4) & "','" & Left(New Random().Next, 15) & "','" & Left(New Random().Next, 30) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            m08Events_InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.m08Events_InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function m08Case_Exit(ByVal vCaseNumber As String) As Boolean
        m08Case_Exit = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m08Case where CaseNumber = '" & cls00Regional.String_Filter(vCaseNumber) & "'")
        If RowCount(ds) > 0 Then
            m08Case_Exit = True
        Else
            m08Case_Exit = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m08CaseDisb_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        m08CaseDisb_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ", Code,Module) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','" & Strings.Left(New Random().Next, 20) & "','')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT SQLCode FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            m08CaseDisb_InitSqlCode = dsTemp.Tables(0).Rows(0)!SQLCode.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function m08CaseDisbD_InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        m08CaseDisbD_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ") VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT TransId FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            m08CaseDisbD_InitSqlCode = dsTemp.Tables(0).Rows(0)!TransId.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Function Disb_Exist(ByVal vModule As String, ByVal vDisbursement As String) As Boolean
        Disb_Exist = False
        Dim ds As New DataSet
        Dim vRsStr As String
        vRsStr = "SELECT * FROM m08Disb WHERE Code = '" & cls00Regional.String_Filter(vDisbursement) & "'"

        If vModule <> "" Then
            vRsStr = vRsStr & " AND Module = '" & vModule & "'"
        End If

        ds = cls00Connection.getDataSet(vRsStr)

        If RowCount(ds) <= 0 Then
            Disb_Exist = False
        Else
            Disb_Exist = True
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Function Role_Exist(ByVal sRole As String, ByVal vModule As String) As Boolean
        Role_Exist = False
        Dim ds As New DataSet
        Select Case vModule
            Case "LAW"
                ds = cls00Connection.getDataSet("SELECT * FROM m01Role WHERE Role = '" & sRole & "'")
                Role_Exist = Not (RowCount(ds) <= 0)
            Case "PROJ", "JOBN"
                ds = cls00Connection.getDataSet("SELECT * FROM m12Roles WHERE Roles = '" & sRole & "'")
                Role_Exist = Not (RowCount(ds) <= 0)
        End Select
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m08Conveyance_InitSqlCode(ByVal pSqlTable As String, ByVal pModule As String, ByVal pCaseNumber As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        m08Conveyance_InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(Module,CaseNumber," & pSqlField & "," & pSqlField2 & ") " _
                                      & "VALUES ('" & pModule & "', '" & pCaseNumber & "', '" & strSysPrefix & "','" & pSqlField2Value & " ')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            m08Conveyance_InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function
    'finish
    Function CaseNumber_Exist(ByVal vCase As String) As Boolean
        CaseNumber_Exist = False
        Dim vRs08Case As New DataSet
        vRs08Case = cls00Connection.getDataSet("SELECT CaseNumber, MainCase, ClientName FROM m08Case WHERE CaseNumber = '" & cls00Regional.String_Filter(vCase) & "'")

        If RowCount(vRs08Case) <= 0 Then
            CaseNumber_Exist = False
        Else
            CaseNumber_Exist = True
            vpSearchItem1 = GetDsValue(vRs08Case, "ClientName")
            vpSearchItem2 = GetDsValue(vRs08Case, "CaseNumber")
            vpSearchItem3 = GetDsValue(vRs08Case, "MainCase")
        End If
    End Function
    'finish
    Function Disbursement_Exist(ByVal vModule As String, ByVal vDisbursement As String) As Boolean
        Disbursement_Exist = False
        Dim vRs08Disb As New DataSet
        Dim vRsStr As String
        vRsStr = "SELECT * FROM m08Disb WHERE Code = '" & cls00Regional.String_Filter(vDisbursement) & "'"
        If vModule <> "" Then
            vRsStr = vRsStr & " AND Module = '" & cls00Regional.String_Filter(vModule) & "'"
        End If
        vRs08Disb = cls00Connection.getDataSet(vRsStr)
        If RowCount(vRs08Disb) <= 0 Then
            Disbursement_Exist = False
        Else
            Disbursement_Exist = True
            vpSearchItem1 = GetDsValue(vRs08Disb, "Unit")
            vpSearchItem2 = GetDsValue(vRs08Disb, "RateCost")
        End If
    End Function

    Sub Case_LWPF(ByVal vCaseNumber As String, ByVal vValueBase As Double, ByVal vStatus As String)
        Dim vRs08Case As New DataSet

        If vStatus = "R" Then
            vValueBase = -vValueBase
        End If
        vRs08Case = cls00Connection.getDataSet("SELECT CaseNumber, Billing FROM m08Case WHERE CaseNumber = '" & cls00Regional.String_Filter(vCaseNumber) & "'")
        Dim vBilling As Double = Val(GetDsValue(vRs08Case, "Billing")) + vValueBase

    End Sub

    'finish
    Public Sub CaseDisb_LWCS(ByVal vCaseNumber As String, _
              ByVal vCode As String, _
              ByVal vQuantity As Double, _
              ByVal vValueBase As Double, _
              ByVal vModule As String, _
              ByVal vAction As String, _
              Optional ByVal vReference As String = "")
        ' Reverse
        If vAction = "R" Then
            GoTo Update
        End If

        Dim vRs08CaseDisb As New DataSet
        Dim vRs08Disb As New DataSet
        Dim vRsStr As String

        vRsStr = "SELECT * FROM m08CaseDisb " & _
                    " WHERE CaseNumber = '" & cls00Regional.String_Filter(vCaseNumber) & "'" & _
                    " AND Code = '" & cls00Regional.String_Filter(vCode) & "'"

        vRs08CaseDisb = cls00Connection.getDataSet(vRsStr)

        ' Does Not Exists - Open Disbursement
        If RowCount(vRs08CaseDisb) <= 0 Then
            vRsStr = "SELECT * FROM m08Disb WHERE " & _
                        "Code = '" & cls00Regional.String_Filter(vCode) & "'"
            vRs08Disb = cls00Connection.getDataSet(vRsStr)

            ' Add To Case Disbursement
            vRsStr = "INSERT INTO m08CaseDisb (" & _
                        "Module, CaseNumber, Code, Entrydate, Description, " & _
                        "Unit, RateCost, RateBill, LedgerCost, LedgerBill, " & _
                        "Gst, DirectQty, DirectAmt, PayvQty, PayvAmt, ApQty, ApAmt, " & _
                        "IncurredQty, IncurredAmt, BilledArQty, BilledArAmt, BilledApQty, BilledApAmt, " & _
                        "RecvQty, RecvAmt, OffsetQty, OffsetAmt, BalQty, BalAmt,EntryStaff,LastAddEditStaff) VALUES "

            vRsStr = vRsStr & "('LWCS', '" & cls00Regional.String_Filter(vCaseNumber) & "', '" & cls00Regional.String_Filter(vCode) & "', " & _
                        "convert(datetime,'" & Now() & "',103), '" & cls00Regional.String_Filter(GetDsValue(vRs08Disb, "Description")) & "', '" & cls00Regional.String_Filter(GetDsValue(vRs08Disb, "Unit")) & "', " & _
                        "'" & Val(GetDsValue(vRs08Disb, "RateCost")) & "', '" & Val(GetDsValue(vRs08Disb, "RateBill")) & "', '" & GetDsValue(vRs08Disb, "LedgerCost") & "', " & _
                        "'" & GetDsValue(vRs08Disb, "LedgerBill") & "', '" & GetDsValue(vRs08Disb, "Gst") & "', " & _
                        "'0', '0', '0', '0', '0', '0', '0', '0','0', '0', '0', '0','0', '0', '0', '0', '0', '0','" & vpStaffId & "', '" & vpStaffId & "')"

            cls00Connection.UpdateData(vRsStr)
        End If ' Does Not Exists - Open Disbursement

        ' Add Direct
        ' - General Disbursement
        ' - Outgoing Mail
        If vModule = "DISB" Or vModule = "EFS" Or vModule = "MAIL" Then
            vRsStr = "INSERT INTO m08CaseDisbD (" & _
                        "Module, CaseNumber, Code, Description, " & _
                        "Reference, Unit, EntryDate, Quantity, " & _
                        "RateCost, CostAmt, SubCode,EntryStaff,LastAddEditStaff) VALUES "

            vRsStr = vRsStr & "('LWCS', '" & cls00Regional.String_Filter(vCaseNumber) & "', '" & cls00Regional.String_Filter(vCode) & "', '" & cls00Regional.String_Filter(vCode) & "', " & _
                        "'" & cls00Regional.String_Filter(vReference) & "', '', " & _
                        "convert(datetime,'" & Now() & "',103), '" & vQuantity & "', " & _
                        "'" & vValueBase / vQuantity & "', '" & vValueBase & "', " & _
                        "'" & vModule & "','" & vpStaffId & "', '" & vpStaffId & "')"
            cls00Connection.UpdateData(vRsStr)
        End If

Update:
        ' Update Case Disbursement
        Select Case vModule
            Case "APIN"
                Call CaseDisb_APIN(vCode, vCaseNumber)
                Call CaseDisb_Balance(vCaseNumber)
            Case "ARIN"
                Call CaseDisb_ARIN(vCode, vCaseNumber)
                Call CaseDisb_Balance(vCaseNumber)
            Case "RECV"
                Call CaseDisb_Recv(vCode, vCaseNumber)
                Call CaseDisb_Balance(vCaseNumber)
            Case "PAYV"
                Call CaseDisb_Payv(vCode, vCaseNumber)
                Call CaseDisb_Balance(vCaseNumber)

                ' DIRECT
                ' General Disbursement
                ' - Outgoing Mail
            Case "DISB", "EFS", "MAIL"
                Call CaseDisb_Direct(vCode, vCaseNumber)
                Call CaseDisb_Balance(vCaseNumber)
        End Select

        ' -----------------------------
        ' Delete Direct
        ' - General Disbursement
        ' - Outgoing Mail
        ' -----------------------------
        If vAction = "R" Then
            Select Case vModule
                Case "DISB", "EFS", "MAIL"
                    vRsStr = "DELETE FROM m08CaseDisbD WHERE CaseNumber = '" & vCaseNumber & "'" & _
                                " AND Code = '" & cls00Regional.String_Filter(vCode) & "'" & _
                                " AND Reference = '" & cls00Regional.String_Filter(vReference) & "'" & _
                                " AND SubCode = '" & vModule & "'"

                    cls00Connection.UpdateData(vRsStr)

                    Call CaseDisb_Direct(vCode, vCaseNumber)
                    Call CaseDisb_Balance(vCaseNumber)
            End Select
        End If
        Call Case_DisbBal(vCaseNumber)

    End Sub

    Public Sub Case_Header(ByVal vModule As String, ByVal vCaseNumber As String, ByVal vAppliedOriginal As Double, ByVal vStatus As String)

        Dim vDs08Case As New DataSet

        If vStatus = "R" Then
            vAppliedOriginal = -vAppliedOriginal
        End If

        vDs08Case = cls00Connection.getDataSet("SELECT CaseNumber, Payment, Receipt, ClBal, ClOpeningBal,code FROM m08Case WHERE CaseNumber = '" & cls00Regional.String_Filter(vCaseNumber) & "'")

        Select Case vModule
            Case "PAYV"
                cls00Connection.UpdateData("Update m08Case set Payment =isnull(Payment,0) + " & vAppliedOriginal & " where code = '" & cls00Regional.String_Filter(GetDsValue(vDs08Case, "Code")) & "'")
            Case "RECV"
                cls00Connection.UpdateData("Update m08Case set Receipt = isnull(Receipt,0)+" & vAppliedOriginal & " where code = '" & cls00Regional.String_Filter(GetDsValue(vDs08Case, "Code")) & "'")
        End Select

        cls00Connection.UpdateData("Update m08Case set ClBal =( isnull(FdOpeningBal,0) +isnull(ClOpeningBal,0)+ isnull(Receipt,0) - isnull(Payment,0)) where Code = '" & cls00Regional.String_Filter(GetDsValue(vDs08Case, "Code")) & "'")
        vDs08Case.Clear() '" & Val(GetDsValue(vDs08Case, "Receipt")) + vAppliedOriginal - (Val(GetDsValue(vDs08Case, "Payment")) + vAppliedOriginal) & "
        vDs08Case.Dispose()
    End Sub



    'finish
    Function CaseDisb_APIN(ByVal vCode As String, ByVal vCaseNumber As String) As Boolean
        CaseDisb_APIN = False
        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BilledApQty = " & _
                            " (SELECT SUM (Quantity) FROM m02Payable, m02PayableDet " & _
                            " WHERE SubCode = 'LWCS' " & _
                            " AND RefType = '" & vCaseNumber & "'" & _
                            " AND CostCode = '" & vCode & "'" & _
                            " AND m02Payable.VoucherNumber = m02PayableDet.VoucherNumber " & _
                            " AND m02Payable.PostStatus = 'P')" & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BilledApQty = 0 WHERE BilledApQty is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BilledApAmt = " & _
                            " (SELECT SUM (m02PayableDet.ValueBase) FROM m02Payable, m02PayableDet " & _
                            " WHERE SubCode = 'LWCS' " & _
                            " AND RefType = '" & vCaseNumber & "'" & _
                            " AND CostCode = '" & vCode & "'" & _
                            " AND m02Payable.VoucherNumber = m02PayableDet.VoucherNumber " & _
                            " AND m02Payable.PostStatus = 'P')" & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BilledApAmt = 0 WHERE BilledApAmt is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")
        CaseDisb_APIN = True
    End Function
    'finish
    Function CaseDisb_Balance(ByVal vCaseNumber As String) As Boolean
        CaseDisb_Balance = False
        ' Incurred = Direct + Payment + Payable
        cls00Connection.UpdateData("UPDATE m08CaseDisb SET IncurredQty = " & _
                            " DirectQty + PayvQty + BilledApQty " & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET IncurredAmt = " & _
                            " DirectAmt + PayvAmt + BilledApAmt " & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'")

        ' Offset = Billing + Receipt
        cls00Connection.UpdateData("UPDATE m08CaseDisb SET OffsetQty = " & _
                            " BilledArQty + RecvQty " & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET OffsetAmt = " & _
                            " BilledArAmt + RecvAmt " & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'")

        ' Balance = Incurred - Offset
        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BalQty = IncurredQty - OffsetQty")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BalAmt = IncurredAmt - OffsetAmt")

        CaseDisb_Balance = True
    End Function
    'finish
    Function CaseDisb_ARIN(ByVal vCode As String, ByVal vCaseNumber As String) As Boolean
        CaseDisb_ARIN = False

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BilledArQty = " & _
                            " (SELECT SUM (Quantity) FROM m02Sales, m02SalesDet " & _
                            " WHERE SubCode = 'LWCS' " & _
                            " AND RefType = '" & vCaseNumber & "'" & _
                            " AND CostCode = '" & vCode & "'" & _
                            " AND m02Sales.VoucherNumber = m02SalesDet.VoucherNumber " & _
                            " AND m02Sales.PostStatus = 'P')" & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BilledArQty = 0 WHERE BilledArQty is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BilledArAmt = " & _
                            " (SELECT SUM (m02SalesDet.ValueBase) FROM m02Sales, m02SalesDet " & _
                            " WHERE SubCode = 'LWCS' " & _
                            " AND RefType = '" & vCaseNumber & "'" & _
                            " AND CostCode = '" & vCode & "'" & _
                            " AND m02Sales.VoucherNumber = m02SalesDet.VoucherNumber " & _
                            " AND m02Sales.PostStatus = 'P')" & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET BilledArAmt = 0 WHERE BilledArAmt is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")
        CaseDisb_ARIN = True
    End Function
    'finish
    Function CaseDisb_Recv(ByVal vCode As String, ByVal vCaseNumber As String) As Boolean
        CaseDisb_Recv = False
        cls00Connection.UpdateData("UPDATE m08CaseDisb SET RecvQty = " & _
                            " (SELECT SUM (Quantity) FROM m02Recv, m02RecvDet " & _
                            " WHERE SubCode = 'LWCS' " & _
                            " AND RefType = '" & vCaseNumber & "'" & _
                            " AND CostCode = '" & vCode & "'" & _
                            " AND m02Recv.VoucherNumber = m02RecvDet.VoucherNumber " & _
                            " AND m02Recv.PostStatus = 'P')" & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET RecvQty = 0 WHERE RecvQty is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET RecvAmt = " & _
                            " (SELECT SUM (ValueBase) FROM m02Recv, m02RecvDet " & _
                            " WHERE SubCode = 'LWCS' " & _
                            " AND RefType = '" & vCaseNumber & "'" & _
                            " AND CostCode = '" & vCode & "'" & _
                            " AND m02Recv.VoucherNumber = m02RecvDet.VoucherNumber " & _
                            " AND m02Recv.PostStatus = 'P')" & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET RecvAmt = 0 WHERE RecvAmt is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")
        CaseDisb_Recv = True
    End Function
    'finish
    Function CaseDisb_Payv(ByVal vCode As String, ByVal vCaseNumber As String) As Boolean
        CaseDisb_Payv = False
        cls00Connection.UpdateData("UPDATE m08CaseDisb SET PayvQty = " & _
                            " (SELECT SUM (Quantity) FROM m02Payv, m02PayvDet " & _
                            " WHERE SubCode = 'LWCS' " & _
                            " AND RefType = '" & vCaseNumber & "'" & _
                            " AND CostCode = '" & vCode & "'" & _
                            " AND m02Payv.VoucherNumber = m02PayvDet.VoucherNumber " & _
                            " AND m02Payv.PostStatus = 'P')" & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET PayvQty = 0 WHERE PayvQty is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET PayvAmt = " & _
                            " (SELECT SUM (ValueBase) FROM m02Payv, m02PayvDet " & _
                            " WHERE SubCode = 'LWCS' " & _
                            " AND RefType = '" & vCaseNumber & "'" & _
                            " AND CostCode = '" & vCode & "'" & _
                            " AND m02Payv.VoucherNumber = m02PayvDet.VoucherNumber " & _
                            " AND m02Payv.PostStatus = 'P')" & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb SET PayvAmt = 0 WHERE PayvAmt is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "'")
        CaseDisb_Payv = True
    End Function
    'finish
    Function CaseDisb_Direct(ByVal vCode As String, ByVal vCaseNumber As String) As Boolean
        CaseDisb_Direct = False
        ' Direct Qty = SUM(m08CaseDisbD.Quantity)
        cls00Connection.UpdateData("UPDATE m08caseDisb SET DirectQty = " & _
                            " (SELECT SUM(Quantity) FROM m08CaseDisbD " & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "')" & _
                            " WHERE Code = '" & vCode & "'" & _
                            " AND CaseNumber = '" & vCaseNumber & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb set DirectQty = 0" & _
                            " WHERE DirectQty is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'")

        ' Direct Amt = SUM(m08CaseDisbD.Amount)
        cls00Connection.UpdateData("UPDATE m08caseDisb SET DirectAmt = " & _
                            " (SELECT SUM(CostAmt) FROM m08CaseDisbD " & _
                            " WHERE CaseNumber = '" & vCaseNumber & "'" & _
                            " AND Code = '" & vCode & "')" & _
                            " WHERE Code = '" & vCode & "'" & _
                            " AND CaseNumber = '" & vCaseNumber & "'")

        cls00Connection.UpdateData("UPDATE m08CaseDisb set DirectAmt = 0" & _
                            " WHERE DirectAmt is NULL " & _
                            " AND CaseNumber = '" & vCaseNumber & "'")
        CaseDisb_Direct = True
    End Function
    'finish
    Sub Case_DisbBal(ByVal vCaseNumber As String)
        'vpRsStr = "UPDATE m08Case SET DisbBalance = " & _
        '" (SELECT SUM(CostAmt) FROM m08CaseDisbD " & _
        '" WHERE CaseNumber = '" & vCaseNumber & "')" & _
        '" WHERE CaseNumber = '" & vCaseNumber & "'"

        cls00Connection.UpdateData("UPDATE m08Case SET DisbBalance = " & _
                    " (SELECT SUM(BalAmt) FROM m08CaseDisb " & _
                    " WHERE CaseNumber = '" & vCaseNumber & "')" & _
                    " WHERE CaseNumber = '" & vCaseNumber & "'")

        cls00Connection.UpdateData("UPDATE m08Case SET DisbBalance = 0 WHERE DisbBalance is NULL " & _
                        " AND CaseNumber = '" & cls00Regional.String_Filter(vCaseNumber) & "'")
    End Sub

    Public Function RecalculateCaseDisb(ByVal vCode As String, ByVal vCaseNumber As String) As Boolean
        RecalculateCaseDisb = False
        If vCode = "" Then Exit Function
        If vCaseNumber = "" Then Exit Function
        Dim Ds As New DataSet 
        Ds = cls00Connection.getDataSet("Select * from m08CaseDisb where Module='LWCS' and CaseNumber ='" & vCaseNumber & "' and Code= '" & vCode & "'")
        If RowCount(Ds) < 1 Then
            'Here is the command for inserting a new record
            Dim intSqlCode As Integer = cls08Law.m08CaseDisb_InitSqlCode("m08CaseDisb", "CaseNumber", "EntryStaff", vpStaffId, vpConnStr)
            If intSqlCode = 0 Then Exit Function
            cls00Connection.UpdateData("UPDATE m08CaseDisb SET " & _
                               " CaseNumber='" & vCaseNumber & "'," & _
                               " Code='" & vCode & "'," & _
                               " Module='LWCS' ," & _
                               " Unit='' ," & _
                               " RateCost=0 , " & _
                               " RateBill=0, " & _
                               " DirectQty=0, " & _
                               " DirectAmt=0, " & _
                               " PayvQty=0, " & _
                               " PayvAmt=0, " & _
                               " ApQty=0, " & _
                               " ApAmt=0, " & _
                               " IncurredQty=0, " & _
                               " IncurredAmt=0, " & _
                               " BilledArQty=0, " & _
                               " BilledArAmt=0, " & _
                               " BilledApQty=0, " & _
                               " BilledApAmt=0, " & _
                               " RecvQty=0, " & _
                               " RecvAmt=0, " & _
                               " OffsetQty=0, " & _
                               " OffsetAmt=0, " & _
                               " BalQty=0, " & _
                               " BalAmt=0, " & _
                               " EntryDate='" & Now & "', " & _
                               " EntryStaff='" & vpStaffId & "', " & _
                               " LastAddEditStaff='" & vpStaffId & "', " & _
                               " LastAddEditDate='" & Now & "' where sqlcode =" & intSqlCode & "")

        End If
        '2nd, if exist, so we have to update PayvQty,ApQty,DirectQty,RecvQty,BilledArQty,IncurredQty,OffsetQty,BalQty,PayvAmt,ApAmt, DirectAmt,RecvAmt,BilledArAmt,IncurredAmt,OffsetAmt,BalAmt to 0 !!! where sub="LWCS" ,itemcode =code, RefType=CaseNo
        cls00Connection.UpdateData("Update m08CaseDisb set  " & _
                                   "PayvQty=0, " & _
                                   "ApQty=0, " & _
                                   "DirectQty=0, " & _
                                   "RecvQty=0, " & _
                                   "BilledArQty=0, " & _
                                   "IncurredQty=0, " & _
                                   "OffsetQty=0, " & _
                                   "BalQty=0, " & _
                                   "PayvAmt=0, " & _
                                   "ApAmt=0, " & _
                                   "DirectAmt=0, " & _
                                   "RecvAmt=0, " & _
                                   "BilledArAmt=0, " & _
                                   "IncurredAmt=0, " & _
                                   "OffsetAmt=0, " & _
                                   "BalAmt=0, " & _
                                   "BilledApQty=0, " & _
                                   "BilledApAmt=0 " & _
                                   "where Module='LWCS' and CaseNumber ='" & vCaseNumber & "' and Code= '" & vCode & "' ")
         
        '3rd, update m02PayvDet, m02PayableDet, m02SalesDet, m02RecvDet, m08CaseDisbD
        Call cls08Law.CaseDisb_APIN(vCode, vCaseNumber)
        Call cls08Law.CaseDisb_ARIN(vCode, vCaseNumber)
        Call cls08Law.CaseDisb_Recv(vCode, vCaseNumber)
        Call cls08Law.CaseDisb_Payv(vCode, vCaseNumber)
        Call cls08Law.CaseDisb_Direct(vCode, vCaseNumber)

        Call cls08Law.CaseDisb_Balance(vCaseNumber)   'include IncurQty/IncurAmt OffsetQty/OffsetAmt BalQty/BalAmt
        Call cls08Law.Case_DisbBal(vCaseNumber)

    End Function
End Class
