Option Explicit On
Imports System.Data.SqlClient
Imports ZSelection
Imports Z33IEats
Imports System.Windows.Forms

Public Class z33IEats
    Public Sub pUpdateTkContractPaidAmount(ByVal pInvoiceNo As String)
        Dim ds02Sales As New DataSet
        Try
            ds02Sales = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber=N'" & cls00Regional.String_Filter(pInvoiceNo) & "'")
            If RowCount(ds02Sales) > 0 Then
                If GetDsValue(ds02Sales, "Source") = "EATS-TKOrd" Then
                    Dim strSql As String = "  UPDATE m33TkContract SET PaidAmount=(SELECT ISNULL(SUM(A.AppliedBase) ,0) FROM m02RecvDet A " &
                                         " INNER JOIN m02Recv B ON A.VoucherNumber=B.VoucherNumber  " &
                                         " INNER JOIN m02Sales C ON A.RefType=C.VoucherNumber  " &
                                         " WHERE B.PostStatus='P' AND A.SubCode='ARIN' AND C.Source='EATS-TKOrd' AND C.MainDetRef=m33TkContract.ContractNo) " &
                                         " WHERE ContractNo='" & cls00Regional.String_Filter(GetDsValue(ds02Sales, "MainDetRef")) & "'"

                    cls00Connection.UpdateData(strSql)
                Else
                    Dim strSql As String = "  UPDATE m33TkContract SET PaidAmount=(SELECT ISNULL(SUM(A.AppliedBase) ,0) FROM m02RecvDet A " &
                                         " INNER JOIN m02Recv B ON A.VoucherNumber=B.VoucherNumber  " &
                                         " INNER JOIN m02Sales C ON A.RefType=C.VoucherNumber  " &
                                         " WHERE B.PostStatus='P' AND A.SubCode='ARIN' AND C.Source='EATS-TK' AND C.MainDetRef=m33TkContract.ContractNo) " &
                                         " WHERE ContractNo='" & cls00Regional.String_Filter(GetDsValue(ds02Sales, "MainDetRef")) & "'"

                    cls00Connection.UpdateData(strSql)
                End If
            End If

            ds02Sales.Clear()
            ds02Sales.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function m33IEats_getFirstMenuItem() As String
        m33IEats_getFirstMenuItem = ""

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT Top 1 * FROM m14Stock  Where (SalesSuspend IS NULL OR SalesSuspend <> 'Y') and MenuItem='Y' ")
        If RowCount(dsTmp) > 0 Then
            m33IEats_getFirstMenuItem = GetDsValue(dsTmp, "StockId")
        End If
        dsTmp.Clear()
        dsTmp.Dispose()

    End Function

    Public Sub m33TkContract_UpdateInvoiceInfo(ByVal pAction As String, ByVal pContractNo As String, ByVal pRev As String, ByVal pInvoiceNo As String)
        Try
            If pContractNo = "" Or pRev = "" Then Exit Sub
            If pAction = "U" Then
                cls00Connection.UpdateData("UPDATE m33TkContractRev SET InvoiceNo='" & cls00Regional.String_Filter(pInvoiceNo) & "' WHERE ContractNo='" & cls00Regional.String_Filter(pContractNo) & "' And Rev='" & cls00Regional.String_Filter(pRev) & "'")
            ElseIf pAction = "R" Then
                cls00Connection.UpdateData("UPDATE m33TkContractRev SET InvoiceNo='' WHERE ContractNo='" & cls00Regional.String_Filter(pContractNo) & "' And Rev='" & cls00Regional.String_Filter(pRev) & "'")
            End If

            cls00Connection.UpdateData("UPDATE m33TkContract SET BilledAmount=(SELECT ISNULL(SUM(AppliedBase) ,0) FROM m02Sales " &
                                     " WHERE PostStatus='P' AND Source='EATS-TK' AND MainDetRef=m33TkContract.ContractNo) " &
                                     " WHERE ContractNo='" & cls00Regional.String_Filter(pContractNo) & "' ")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m33TkContract_UpdateInvoiceInfoTKOrd(ByVal pAction As String, ByVal pContractNo As String, ByVal pRev As String, ByVal pInvoiceNo As String)
        Try
            If pContractNo = "" And pRev = "" Then Exit Sub

            If pAction = "U" Then
                cls00Connection.UpdateData("  UPDATE m33TkContractRev SET InvoiceNo='" & cls00Regional.String_Filter(pInvoiceNo) &
                                           "'   WHERE ContractNo='" & cls00Regional.String_Filter(pContractNo) &
                                           "'   And Rev='" & cls00Regional.String_Filter(pRev) & "'")

                cls00Connection.UpdateData("UPDATE m33TKOrderRev SET InvSt='P' 
                                                WHERE ContractNo='" & cls00Regional.String_Filter(pContractNo) & "' 
                                                AND InvNo=N'" & cls00Regional.String_Filter(pInvoiceNo) & "' ")

            ElseIf pAction = "R" Then
                cls00Connection.UpdateData("UPDATE m33TKOrderRev SET InvSt='V' 
                                                WHERE ContractNo='" & cls00Regional.String_Filter(pContractNo) & "' 
                                                AND InvNo=N'" & cls00Regional.String_Filter(pInvoiceNo) & "' ")
                cls00Connection.UpdateData("UPDATE m33TkContractRev SET InvoiceNo='' 
                                                WHERE ContractNo='" & cls00Regional.String_Filter(pContractNo) & "' 
                                                AND InvoiceNo=N'" & cls00Regional.String_Filter(pInvoiceNo) & "' ")
            End If

            cls00Connection.UpdateData("UPDATE m33TkContract SET 
                                BilledAmount=(SELECT ISNULL(SUM(AppliedBase) ,0) FROM m02Sales 
                                WHERE PostStatus='P' AND Source='EATS-TKOrd' AND MainDetRef=m33TkContract.ContractNo) 
                                WHERE ContractNo='" & cls00Regional.String_Filter(pContractNo) & "' ")


        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m33MealSupplyContract_StartBranch(ByVal pCode As Decimal)
        Dim dsBranch As DataSet = cls00Connection.getDataSet("SELECT * FROM m03CompanyBranch WHERE Code=" & pCode)
        If RowCount(dsBranch) <= 0 Then Exit Sub

        Dim intSqlCode As Integer = cls00Common.InitSqlCode("m33MealSuppContract", "ContractID", "EntryStaff", vpStaffId, vpConnStr)
        If intSqlCode = 0 Then Exit Sub
        Dim dsLength As New DataSet
        dsLength = pGetTableFields("m33MealSuppContract", vpConnStr)
        Dim entryStaff As String = Strings.Left(cls00Regional.String_Filter(vpStaffId), pGetFieldLength(dsLength, "entryStaff"))
        Dim entryDate As String = "convert(datetime,'" & Now.ToString("dd/MM/yyyy HH:mm") & "',103)"
        Dim contractDate As String = "convert(datetime,'" & Today.ToString("dd/MM/yyyy") & "',103)"
        Dim ContractID As String = cls00DocControl.DocControl_Add("MCN", 6, Format(Today, "yyMM"))
        ContractID = Strings.Left(cls00Regional.String_Filter(ContractID), pGetFieldLength(dsLength, "ContractID"))
        Dim Slot1, Slot2, Slot3, Slot4, Slot5, Slot6, Slot7, Slot8 As String
        Dim CustCode, CustName, BranchID, BranchName, DeliveryStaff, DeliveryVehicle, AddBlock, AddNos, AddFloor, AddUnit, AddBuilding, AddStreet, AddPostal, AddCity, AddState, AddCountry, Telephone, Address1, ContactPerson As String

        Slot1 = Strings.Left(cls00Regional.String_Filter(vppMealSuppSlot1Time), pGetFieldLength(dsLength, "Slot1"))
        Slot2 = Strings.Left(cls00Regional.String_Filter(vppMealSuppSlot2Time), pGetFieldLength(dsLength, "Slot2"))
        Slot3 = Strings.Left(cls00Regional.String_Filter(vppMealSuppSlot3Time), pGetFieldLength(dsLength, "Slot3"))
        Slot4 = Strings.Left(cls00Regional.String_Filter(vppMealSuppSlot4Time), pGetFieldLength(dsLength, "Slot4"))
        Slot5 = Strings.Left(cls00Regional.String_Filter(vppMealSuppSlot5Time), pGetFieldLength(dsLength, "Slot5"))
        Slot6 = Strings.Left(cls00Regional.String_Filter(vppMealSuppSlot6Time), pGetFieldLength(dsLength, "Slot6"))
        Slot7 = Strings.Left(cls00Regional.String_Filter(vppMealSuppSlot7Time), pGetFieldLength(dsLength, "Slot7"))
        Slot8 = Strings.Left(cls00Regional.String_Filter(vppMealSuppSlot8Time), pGetFieldLength(dsLength, "Slot8"))

        CustCode = ""
        CustName = ""
        Dim dsTemp As New DataSet
        If Not dsBranch Is Nothing Then
            If RowCount(dsBranch) > 0 Then
                CustCode = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "CompanyID")), pGetFieldLength(dsLength, "CustCode"))
                dsTemp = cls00Connection.getDataSet("select name from m03Company where ID=N'" & cls00Regional.String_Filter(CustCode) & "'")
                If RowCount(dsTemp) > 0 Then CustName = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsTemp, "name")), pGetFieldLength(dsLength, "CustName"))
            End If
        End If
        BranchID = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "BranchID")), pGetFieldLength(dsLength, "BranchID"))
        BranchName = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "Name")), pGetFieldLength(dsLength, "BranchName"))


        DeliveryStaff = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "DeliveryStaff")), pGetFieldLength(dsLength, "DeliveryStaff"))
        DeliveryVehicle = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "DeliveryVehicle")), pGetFieldLength(dsLength, "DeliveryVehicle"))
        AddBlock = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddBlock")), pGetFieldLength(dsLength, "AddBlock"))
        AddNos = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddNos")), pGetFieldLength(dsLength, "AddNos"))
        AddFloor = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddFloor")), pGetFieldLength(dsLength, "AddFloor"))
        AddUnit = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddUnit")), pGetFieldLength(dsLength, "AddUnit"))
        AddBuilding = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddBuilding")), pGetFieldLength(dsLength, "AddBuilding"))
        AddStreet = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddStreet")), pGetFieldLength(dsLength, "AddStreet"))
        AddPostal = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddPostal")), pGetFieldLength(dsLength, "AddPostal"))
        AddCity = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddCity")), pGetFieldLength(dsLength, "AddCity"))
        AddState = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddState")), pGetFieldLength(dsLength, "AddState"))
        AddCountry = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "AddCountry")), pGetFieldLength(dsLength, "AddCountry"))
        Telephone = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "Telephone")), pGetFieldLength(dsLength, "Telephone"))
        Address1 = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "Address1")), pGetFieldLength(dsLength, "Address1"))
        ContactPerson = Strings.Left(cls00Regional.String_Filter(GetDsValue(dsBranch, "ContactPerson")), pGetFieldLength(dsLength, "ContactPerson"))

        Dim startDate As String = "convert(datetime,'" & Today.AddDays(1).ToString("dd/MM/yyyy") & "',103)"
        If IsDate(GetDsValue(dsBranch, "ContractStartDate")) AndAlso CDate(GetDsValue(dsBranch, "ContractStartDate")) > Today Then
            startDate = "convert(datetime,'" & CDate(GetDsValue(dsBranch, "ContractStartDate")).ToString("dd/MM/yyyy") & "',103)"
        End If
        Dim sqlStr As String = "update m33MealSuppContract set ST='O', Rev='001',ContractID=N'" & ContractID & "',contractDate=" & contractDate & ",startDate=" & startDate & ""
        sqlStr = sqlStr & ",Slot1=N'" & Slot1 & "',Slot2=N'" & Slot2 & "',Slot3=N'" & Slot3 & "',Slot4=N'" & Slot4 & "',Slot5=N'" & Slot5 & "',Slot6=N'" & Slot6 & "',Slot7=N'" & Slot7 & "',Slot8=N'" & Slot8 & "'  "
        sqlStr = sqlStr & ",ContactType='COMPANY',CustCode=N'" & CustCode & "', CustName=N'" & CustName & "', BranchID=N'" & BranchID & "', BranchName=N'" & BranchName & "', DeliveryStaff=N'" & DeliveryStaff & "', DeliveryVehicle=N'" & DeliveryVehicle & "', AddBlock=N'" & AddBlock & "', AddNos=N'" & AddNos & "', AddFloor=N'" & AddFloor & "'"
        sqlStr = sqlStr & ", AddUnit=N'" & AddUnit & "', AddBuilding=N'" & AddBuilding & "', AddStreet=N'" & AddStreet & "', AddPostal=N'" & AddPostal & "', AddCity=N'" & AddCity & "', AddState=N'" & AddState & "', AddCountry=N'" & AddCountry & "', Telephone=N'" & Telephone & "', Address1=N'" & Address1 & "', ContactPerson=N'" & ContactPerson & "'"
        sqlStr = sqlStr & ",EntryStaff=N'" & entryStaff & "',EntryDate=" & entryDate & ",LastAddEditStaff=N'" & entryStaff & "',LastAddEditDate=" & entryDate & " where code=" & intSqlCode
        cls00Connection.UpdateData(sqlStr)
        Dim codeContract As Integer = intSqlCode
        cls00Connection.UpdateData("update m03CompanyBranch set  RefContractCode=" & codeContract & ",RefContractNo=N'" & ContractID & "' where code=" & pCode)

        intSqlCode = cls00Common.InitSqlCode("m33MealContractScheDay", "ScheDayID", "EntryStaff", vpStaffId, vpConnStr)
        Dim codeScheDayCode As Integer = intSqlCode
        If intSqlCode <> 0 Then
            Dim mon, tue, wed, thu, fri, sat, sun, ho As Integer
            mon = vppMealSuppMon
            tue = vppMealSuppTue
            wed = vppMealSuppWed
            thu = vppMealSuppThu
            fri = vppMealSuppFri
            sat = vppMealSuppSat
            sun = vppMealSuppSun
            ho = vppMealSuppHo
            dsLength = pGetTableFields("m33MealContractScheDay", vpConnStr)
            Dim ScheDayID As String = cls00DocControl.DocControl_Add("SCH", 4, Format(Now, "yyMM"))
            sqlStr = "UPDATE m33MealContractScheDay SET ContractID =N'" & ContractID & "', Rev ='001', Seq ='010', ScheDayID =N'" & ScheDayID & "' "
            sqlStr = sqlStr & ",Mon =" & mon & ", Tue =" & tue & ", Wed =" & wed & ", Thu =" & thu & ",Fri =" & fri & ", Sat =" & sat & ", Sun =" & sun & ", PubHoliday =" & ho & ","
            sqlStr = sqlStr & " MealSupplyContractCode =" & codeContract & ",EntryStaff=N'" & entryStaff & "',EntryDate=" & entryDate & ",LastAddEditStaff=N'" & entryStaff & "',LastAddEditDate=" & entryDate & " WHERE CODE = " & intSqlCode
            cls00Connection.UpdateData(sqlStr)
        End If

        Dim pMealItem As String = cls33IEats.m33IEats_getFirstMenuItem()
        intSqlCode = cls00Common.InitSqlCode("m33MealContractScheMeal", "MealID", "EntryStaff", vpStaffId, vpConnStr)
        If intSqlCode <> 0 Then
            Dim ScheDayID As String = cls00DocControl.DocControl_Add("SCH", 4, Format(Now, "yyMM"))
            sqlStr = "UPDATE m33MealContractScheMeal SET ContractID =N'" & ContractID & "', Rev ='001', ScheDayID =N'" & ScheDayID & "', "
            sqlStr = sqlStr & "MealID=N'" & cls00Regional.String_Filter(pMealItem) & "', SlotNo=1, Pax=0, Remarks=N'', MealSupplyCOntractCode=" & codeContract & ", MealContractScheDayCode=" & codeScheDayCode & ", "
            sqlStr = sqlStr & "UnitPrice =" & 0 & ", TotalAmount =" & 0 & ", MealDesc=N'" & cls00Regional.String_Filter(cls14Stock.m14Stock_Descrip1(pMealItem)) & "', EntryStaff=N'" & entryStaff & "',EntryDate=" & entryDate & ","
            sqlStr = sqlStr & "LastAddEditStaff=N'" & entryStaff & "',LastAddEditDate=" & entryDate & " WHERE CODE = " & intSqlCode
            cls00Connection.UpdateData(sqlStr)
        End If

        dsTemp = cls00Connection.getDataSet("select * from m33MealSuppContract where code=" & codeContract)
        If RowCount(dsTemp) > 0 Then
            If GetDsValue(dsTemp, "St").ToUpper = "O" Then
                Dim dsScheDay As New DataSet
                dsScheDay = cls00Connection.getDataSet("select 1 from m33MealContractScheDay WHERE  MealSupplyContractCode=" & codeContract)
                If RowCount(dsScheDay) > 0 Then
                    cls00Connection.UpdateData("UPDATE m33MealSuppContract SET ST='P',TerminateDate=null WHERE Code=" & codeContract)
                End If
            End If
        End If
    End Sub

    Public Sub m33MealSupplyContract_StopBranch(ByVal pCode As Decimal, ByVal pIsPromptTerminateDate As Boolean)
        Dim dsBranch As DataSet = cls00Connection.getDataSet("SELECT * FROM m03CompanyBranch WHERE Code=" & pCode)
        If RowCount(dsBranch) <= 0 Then Exit Sub
        Dim RefContractNo As String = GetDsValue(dsBranch, "RefContractNo")
        If RefContractNo = "" Then Exit Sub

        Dim TerminateDate As String = Today.ToString("dd/MM/yyyy")
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT MAX(EventDate) As TerminateDate FROM m02So WHERE DocType='MESU' And OrderType='GEN' And RefMealContract=N'" & cls00Regional.String_Filter(RefContractNo) & "' And PostStatus<>'V'")
        If RowCount(dsTmp) > 0 Then
            If IsDate(GetDsValue(dsTmp, "TerminateDate")) Then
                TerminateDate = CDate(GetDsValue(dsTmp, "TerminateDate")).AddDays(1).ToString("dd/MM/yyyy")
            End If
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        If pIsPromptTerminateDate Then
            vpError = False
            Dim f33TerminateDate As New f33TerminateDate
            f33TerminateDate.vTerminateDate = TerminateDate
            f33TerminateDate.ShowDialog()
            If vpError Then
                Exit Sub
            Else
                TerminateDate = f33TerminateDate.vTerminateDate
            End If
            f33TerminateDate.Close()
            f33TerminateDate.Dispose()
        End If

        If pDeGenerateSalesOrder(RefContractNo, CDate(TerminateDate)) Then
            cls00Connection.UpdateData("UPDATE m33MealSuppContract SET ST='T', TerminateDate=CONVERT(DATETIME, '" & TerminateDate & "', 103) WHERE ContractID=N'" & RefContractNo & "'")
            cls00Connection.UpdateData("UPDATE m03CompanyBranch SET ContractStartDate=Null WHERE Code=" & pCode)
        End If

        MsgBox("Terminate Done!")
    End Sub

    Private Function pDeGenerateSalesOrder(ByVal RefMealContract As String, ByVal pStartDate As Date) As Boolean
        pDeGenerateSalesOrder = False
        Try
            'change status to void for eventdate > end date
            Dim dsCheck As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SO WHERE (Ast='Y' OR BillStatus='Y') And DocType='MESU' And OrderType = 'GEN' And RefMealContract = '" & cls00Regional.String_Filter(RefMealContract) & "' And EventDate>=Convert(Date, '" & pStartDate & "', 103) ")

            If RowCount(dsCheck) > 0 Then
                MsgBox("Some Order already generated invoice.")
                Exit Function
            End If

            Dim Sql As String = "UPDATE m02SO SET PostStatus = 'V' WHERE DocType='MESU' And OrderType='GEN' And RefMealContract='" & cls00Regional.String_Filter(RefMealContract) & "' And EventDate>=Convert(Date, '" & pStartDate & "', 103)"
            cls00Connection.UpdateData(Sql)
            pDeGenerateSalesOrder = True
        Catch ex As Exception
            MsgBox("<z33IEats.pDeGenerateSalesOrder> " & ex.Message)
        End Try
    End Function

    Public Function m33OrderConfirmation_Update(ByVal pCode As String, ByVal pPrompt As Boolean) As Boolean
        m33OrderConfirmation_Update = False
        vpUpdateRefresh = False

        Dim vMultDel As Boolean = False

        Dim dsTemp As New DataSet
        dsTemp = cls00Connection.getDataSet("SELECT * FROM m02SO WHERE Code=" & pCode & " ")
        If RowCount(dsTemp) = 0 Then Exit Function
        Try

            If GetDsValue(dsTemp, "PostStatus") = "O" Then

                Dim dsTempDet As New DataSet
                dsTempDet = cls00Connection.getDataSet("SELECT * FROM m02SODet WHERE SONumber=N'" & GetDsValue(dsTemp, "SONumber") & "' ")
                If RowCount(dsTempDet) <= 0 Then
                    If pPrompt Then
                        MsgBox("Can not update, please key in Detail Items first")
                    End If
                    Exit Function
                End If

                If vppIEatValidVoucher Then
                    For i = 0 To RowCount(dsTempDet) - 1
                        If GetDsValue(dsTempDet, "SubCode", i) = "PVOU" Then
                            If m33OrderConfirmation_CheckInvalidVoucher(GetDsValue(dsTempDet, "RefType", i), GetDsValue(dsTempDet, "SONumber", i), "UPDATE") Then
                                Exit Function
                            End If
                        End If
                    Next
                End If

                If GetDsValue(dsTemp, "CustCode").Trim = "" Then
                    vpError = True
                    cls00Regional.ClearAllSearchItems()
                    vpSearchItem2 = GetDsValue(dsTemp, "CustName").Trim
                    vpSearchItem3 = GetDsValue(dsTemp, "ContactType").Trim
                    If pPrompt Then
                        Dim f03ContactMasterSel As New f03ContactMasterSel
                        f03ContactMasterSel.vRefSoCode = pCode
                        f03ContactMasterSel.ShowDialog()
                        f03ContactMasterSel.Dispose()
                        If vpError = False Then
                            cls00Connection.UpdateData("update m02so set ContactType=N'" & cls00Regional.String_Filter(vpSearchItem3) & "',CustCode=N'" & cls00Regional.String_Filter(vpSearchItem1) & "',CustName=N'" & cls00Regional.String_Filter(vpSearchItem2) & "'  where code=" & pCode)
                            dsTemp = cls00Connection.getDataSet("SELECT * FROM m02SO WHERE Code=" & pCode & " ")
                        Else
                            Exit Function
                        End If
                    End If
                End If

                Dim dsDeli As DataSet = cls00Connection.getDataSet("select max(NoDel) as MultiDeli from m02sodet where SoNumber = N'" & GetDsValue(dsTemp, "SONumber") & "' ")
                If Val(GetDsValue(dsDeli, "MultiDeli")) > 0 Then
                    vMultDel = True
                    vpError = True
                    If pPrompt Then
                        Dim f33OrderConMultiDeli As New f33OrderConMultiDeli
                        f33OrderConMultiDeli.txtSo.Text = GetDsValue(dsTemp, "SONumber")
                        f33OrderConMultiDeli.ShowDialog()
                        If vpError = False Then

                        Else
                            Exit Function
                        End If
                    End If
                End If

                vpFilter = False

                Dim confirmedDate As Date = Date.Now
                If pPrompt Then
                    Using f33OrderConfirmationUpdate As New f33OrderConfirmationUpdate
                        f33OrderConfirmationUpdate.vCustCode = GetDsValue(dsTemp, "CustCode")
                        f33OrderConfirmationUpdate.mskActionDate.Text = Now
                        f33OrderConfirmationUpdate.ShowDialog()

                        If vpFilter = False Then Exit Function
                        confirmedDate = CDate(f33OrderConfirmationUpdate.mskActionDate.Text)
                    End Using
                End If

                Dim comments = "Update Order; Bill Status-" & GetDsValue(dsTemp, "BillStatus").ToUpper &
                    "; Post Status-" & GetDsValue(dsTemp, "PostStatus").ToUpper &
                    "; Account Status-" & GetDsValue(dsTemp, "PostStatus").ToUpper
                pInsertBeginTransaction(GetDsValue(dsTemp, "SONumber"), comments)

                'duplicate SO based on the total number of delivery
                If Val(GetDsValue(dsDeli, "MultiDeli")) >= 2 Then
                    'pInsertEventType(GetDsValue(dsTemp, "SONumber"), GetDsValue(dsTemp, "SONumber"), GetDsValue(dsTemp, "MainRefCode"))
                    Dim SONumber As String = ""
                    Dim Number As String = ""
                    For i = 1 To Val(GetDsValue(dsDeli, "MultiDeli")) - 1
                        Number = String.Format("{0:00}", i + 1)
                        SONumber = GetDsValue(dsTemp, "SONumber") & "(" & Number & ")"

                        pDuplicateSOHeader(pCode, SONumber)
                        'pInsertEventType(GetDsValue(dsTemp, "SONumber"), SONumber, i + 1)
                        pDuplicateSODet(GetDsValue(dsTemp, "SONumber"), SONumber)
                        pConvertSODet(GetDsValue(dsTemp, "SONumber"), SONumber, i + 1)
                        pDupRecalulate(SONumber, dsTemp)
                    Next

                    'update eventDate and time for header
                    pUpdateEventDateSO(GetDsValue(dsTemp, "SONumber"), 1)
                End If


                Dim rev As String = ""
                If GetDsValue(dsTemp, "rev").Trim = "" Then
                    rev = "00"
                Else
                    rev = Format(Val(GetDsValue(dsTemp, "rev")) + 1, "00")
                End If
                cls00Connection.UpdateData("UPDATE m02SO SET PostStatus='P',rev='" & rev & "', ConfirmDate=CONVERT(DATETIME,'" & confirmedDate & "',103) WHERE Code=" & pCode)

                Dim CookingDate As Date
                If IsDate(GetDsValue(dsTemp, "DeliveryDate")) Then
                    CookingDate = CDate(GetDsValue(dsTemp, "DeliveryDate"))
                    If IsDate(CookingDate.ToString("dd/MM/yyyy") & " " & GetDsValue(dsTemp, "DeliveryTime")) Then
                        CookingDate = CDate(CookingDate.ToString("dd/MM/yyyy") & " " & GetDsValue(dsTemp, "DeliveryTime"))
                    Else
                        CookingDate = CDate(CookingDate.ToString("dd/MM/yyyy") & " 00:00:00")
                    End If

                    Dim DeliveryLeadTime As Decimal = 0, CookLeadTime As Decimal = 0
                    Dim dsMenu As DataSet = cls00Connection.getDataSet("SELECT CookLeadTime, DeliveryLeadTime FROM m33Menu WHERE MenuGroupID='" & cls00Regional.String_Filter(GetDsValue(dsTemp, "MenuGroupID")) & "' " &
                                                                                "And MenuID='" & cls00Regional.String_Filter(GetDsValue(dsTemp, "MenuID")) & "'")
                    If RowCount(dsMenu) > 0 Then
                        DeliveryLeadTime = Val(GetDsValue(dsMenu, "DeliveryLeadTime"))
                        CookLeadTime = Val(GetDsValue(dsMenu, "CookLeadTime"))
                    End If

                    dsMenu.Clear()
                    dsMenu.Dispose()

                    CookingDate = CookingDate.AddMinutes(-(CookLeadTime - DeliveryLeadTime))
                    If vppIEatDonotDefaultCookTimeOnUpdate Then
                        Dim tspan As New TimeSpan
                        If TimeSpan.TryParse(GetDsValue(dsTemp, "SchCookTime"), tspan) Then
                            CookingDate = CookingDate.Date.Add(tspan)
                        Else
                            CookingDate = CookingDate.Date
                        End If
                    End If
                    cls00Connection.UpdateData("UPDATE m02SO SET SchCookDate=CONVERT(DATE, '" & CookingDate.ToString("dd/MM/yyyy") & "', 103), SchCookTime='" & CookingDate.ToString("HH:mm") & "' WHERE Code=" & pCode)
                End If

                cls00Connection.UpdateData("UPDATE m02SO SET MainSoNo = SoNumber WHERE (MainSoNo is null or MainSoNo = '') and Code=" & pCode)
                If Val(GetDsValue(dsDeli, "MultiDeli")) > 0 Then
                    cls00Connection.UpdateData("UPDATE m02SO SET PostStatus='P', ConfirmDate=CONVERT(DATETIME,'" & confirmedDate & "',103) WHERE MainSoNo =N'" & GetDsValue(dsTemp, "SONumber") & "'")
                    Dim dsMulti As New DataSet
                    dsMulti = cls00Connection.getDataSet("select rev,code from m02SO where MainSoNo =N'" & GetDsValue(dsTemp, "SONumber") & "'")
                    If RowCount(dsMulti) > 0 Then
                        For i = 0 To RowCount(dsMulti) - 1
                            If GetDsValue(dsMulti, "rev", i).Trim = "" Then
                                rev = "00"
                            Else
                                rev = Format(Val(GetDsValue(dsMulti, "rev", i)) + 1, "00")
                            End If
                            cls00Connection.UpdateData("update m02so set rev='" & rev & "' where code=" & Val(GetDsValue(dsMulti, "code", i)))
                        Next
                    End If
                End If


                Call m33OrderConfirmation_Update_SLSO(dsTemp, dsTempDet, "U")
                If vppChangeSalesmanToUpdateStaff Then
                    If GetDsValue(dsTemp, "InChargeCode").Trim = "" Then
                        cls00Connection.UpdateData("update m02SO set InChargeCode=N'" & Strings.Left(cls00Regional.String_Filter(vpStaffId), 25) & "' where code=" & pCode)
                    Else
                        If pPrompt Then
                            If MsgBox("Confirm change Salesman from " & GetDsValue(dsTemp, "InChargeCode") & " to " & vpStaffId, MsgBoxStyle.YesNo + MsgBoxStyle.DefaultButton2) = MsgBoxResult.Yes Then
                                cls00Connection.UpdateData("update m02SO set InChargeCode=N'" & Strings.Left(cls00Regional.String_Filter(vpStaffId), 25) & "' where code=" & pCode)
                            End If
                        Else
                            cls00Connection.UpdateData("update m02SO set InChargeCode=N'" & Strings.Left(cls00Regional.String_Filter(vpStaffId), 25) & "' where code=" & pCode)
                        End If
                    End If
                End If

                If vppUpdateAndPostAccount Then
                    Dim invoiceDate As String = Today.ToString("dd/MM/yyyy")
                    If vppSetInvoiceDateSameasEventDate And IsDate(GetDsValue(dsTemp, "EventDate")) Then
                        invoiceDate = CDate(GetDsValue(dsTemp, "EventDate")).ToString("dd/MM/yyyy")
                    End If
                    Call m33OrderConfirmation_PostAccount(pCode, False, invoiceDate)
                End If

                'If vppUpdateAndPostKitchen And Not vpMod3347 Then
                '    Dim dsSubOrder As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SO WHERE MainSoNo=N'" & GetDsValue(dsTemp, "SoNumber") & "' AND KSt ='O' ")
                '    For i = 0 To RowCount(dsSubOrder) - 1
                '        Call m33OrderConfirmation_PostKitchen(GetDsValue(dsSubOrder, "SoNumber", i), False)
                '    Next

                '    dsSubOrder.Clear()
                '    dsSubOrder.Dispose()
                'End If
                If vppUpdateAndPostKitchen Then
                    Dim dsSubOrder As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SO WHERE MainSoNo=N'" & GetDsValue(dsTemp, "SoNumber") & "' AND KSt ='O' ")
                    For i = 0 To RowCount(dsSubOrder) - 1
                        If vppWhenCatPrexNotEmpty = True Then
                            If GetDsValue(dsSubOrder, "CatPrex", i) = "" Then
                                Continue For
                            End If
                        End If
                        Call m33OrderConfirmation_PostKitchen(GetDsValue(dsSubOrder, "SoNumber", i), False)
                    Next

                    dsSubOrder.Clear()
                    dsSubOrder.Dispose()
                End If
                dsTempDet.Clear()
                dsTempDet.Dispose()

                If vppSysEventLog = "Y" Then
                    Dim comm = "Status=" & cls00Common.pGetFiledValue("m02SO", "PostStatus", "SONumber", GetDsValue(dsTemp, "SONumber"), vpConnStr) &
                        "; Account Status=" & cls00Common.pGetFiledValue("m02SO", "Ast", "SONumber", GetDsValue(dsTemp, "SONumber"), vpConnStr)
                    Call cls07Maintain.EventLog_Insert(vpStaffId, "ORDER CONFIRMATION", GetDsValue(dsTemp, "SoNumber"), "UPDATE", Now, 0, 0, 0, GetDsValue(dsTemp, "CustCode"), comm, pCode)
                End If

                dsTemp.Clear()
                dsTemp.Dispose()
            End If
            m33OrderConfirmation_Update = True
            vpUpdateRefresh = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function pUpdateEventDateSO(SoNumber As String, NoDel As Decimal) As Boolean
        Try
            Dim ds As DataSet = cls00Connection.getDataSet("Select top 1 * from m02SoDet where SoNumber = N'" & SoNumber & "' and NoDel = " & NoDel)
            Dim EventDate As String = GetDsValue(ds, "EventDate")
            Dim EventTime As String = GetDsValue(ds, "EventTime")
            Dim DeliveryDate As String = GetDsValue(ds, "DeliveryDate")
            Dim DeliveryTime As String = GetDsValue(ds, "DeliveryTime")
            Dim CollectionDate As String = GetDsValue(ds, "CollectionDate")
            Dim CollectionTime As String = GetDsValue(ds, "CollectionTime")

            If IsDate(EventDate) Then
                cls00Connection.UpdateData("Update m02So set EventDate = Convert(Date, '" & EventDate & "', 103)  where SoNumber = N'" & SoNumber & "'")
            Else
                cls00Connection.UpdateData("Update m02So set EventDate = null  where SoNumber = '" & SoNumber & "' ")
            End If

            If IsDate(EventTime) Then
                cls00Connection.UpdateData("Update m02So set EventTime = '" & EventTime & "' where SoNumber = N'" & SoNumber & "' ")
            Else
                cls00Connection.UpdateData("Update m02So set EventTime = null where SoNumber = N'" & SoNumber & "' ")
            End If

            If IsDate(DeliveryDate) Then
                cls00Connection.UpdateData("Update m02So set DeliveryDate = Convert(Date, '" & DeliveryDate & "', 103)  where SoNumber = N'" & SoNumber & "'")
            Else
                cls00Connection.UpdateData("Update m02So set DeliveryDate = null  where SoNumber = '" & SoNumber & "' ")
            End If

            If IsDate(DeliveryTime) Then
                cls00Connection.UpdateData("Update m02So set DeliveryTime = '" & DeliveryTime & "' where SoNumber = N'" & SoNumber & "' ")
            Else
                cls00Connection.UpdateData("Update m02So set DeliveryTime = null where SoNumber = N'" & SoNumber & "' ")
            End If

            If IsDate(CollectionDate) Then
                cls00Connection.UpdateData("Update m02So set CollectionDate = Convert(Date, '" & CollectionDate & "', 103)  where SoNumber = N'" & SoNumber & "'")
            Else
                cls00Connection.UpdateData("Update m02So set CollectionDate = null  where SoNumber = '" & SoNumber & "' ")
            End If

            If IsDate(CollectionTime) Then
                cls00Connection.UpdateData("Update m02So set CollectionTime = '" & CollectionTime & "' where SoNumber = N'" & SoNumber & "' ")
            Else
                cls00Connection.UpdateData("Update m02So set CollectionTime = null where SoNumber = N'" & SoNumber & "' ")
            End If

            'Dim vNumberItem As Integer, vDistValueOriginal As Double
            'Dim vTotalQuantity As Double
            'vDistValueOriginal = 0
            'vNumberItem = 0
            'vTotalQuantity = 0

            'Dim dsTemp As New DataSet
            'dsTemp = cls00Connection.getDataSet("SELECT * FROM m02SODet WHERE SONumber='" & SONumber & "' ")
            'For a = 0 To RowCount(dsTemp) - 1
            '    vNumberItem = vNumberItem + 1
            '    vTotalQuantity = vTotalQuantity + Val(GetDsValue(dsTemp, "QuantityOrder", a))
            '    vDistValueOriginal = vDistValueOriginal + Val(GetDsValue(dsTemp, "ValueOriginal", a))
            'Next a
            'cls00Connection.UpdateData("UPDATE m02SO SET NumberItem=" & vNumberItem & ",TotalQuantity=" & vTotalQuantity & ",ValueOriginal=" & vDistValueOriginal & _
            '                           ", BalanceOriginal=" & Val(vDistValueOriginal) - Val(GetDsValue(vDs33OrderConfirmation, "BillOriginal")) & " WHERE SONumber='" & SONumber & "'")

            pUpdateEventDateSO = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m33OrderConfirmation_Update_SLSO(ByVal vDs02SO As DataSet, ByVal vDs02SODist As DataSet, ByVal pAction As String) As Boolean
        m33OrderConfirmation_Update_SLSO = False
        Try
            If pAction <> "U" And pAction <> "R" Then Exit Function
            cls00Connection.UpdateData("Update m02SoDet SET quantityBill =(select isnull(SUM(isnull(m02SalesDet.quantity,0)),0) FROM m02Sales,m02SalesDet WHERE m02Sales.VoucherNumber=m02SalesDet.VoucherNumber AND m02SalesDet.SoNumber = m02SoDet.SONumber AND m02SalesDet.SoCode=m02SoDet.Code AND m02Sales.PostStatus='P' ) from m02SoDet where m02SoDet.SoNumber  = N'" & GetDsValue(vDs02SO, "SoNumber") & "'")
            If RowCount(vDs02SODist) > 0 Then
                For a = 0 To RowCount(vDs02SODist) - 1
                    If GetDsValue(vDs02SODist, "SubCode") = "STCK" Then
                        Call cls14Stock.m14Stock_SO(vDs02SO, vDs02SODist, pAction, a)
                    End If
                Next a
            End If
            m33OrderConfirmation_Update_SLSO = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m33OrderConfirmation_PostAccount(ByVal pCode As Integer, Optional ByVal pPrompt As Boolean = True, Optional ByVal invoiceDate As String = "") As String
        m33OrderConfirmation_PostAccount = ""
        Dim vSOnumber As String
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("select * from m02SO where code=" & pCode)

        If RowCount(ds) <= 0 Then Exit Function


        ''Checking
        If GetDsValue(ds, "SoNumber") <> GetDsValue(ds, "MainSoNo") Then
            If pPrompt Then MsgBox("Can not [Post Account]! This Record is not Original Record.")
            Exit Function
        End If

        Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m02SoDet where SoNumber='" & cls00Regional.String_Filter(GetDsValue(ds, "SoNumber")) & "'")
        Dim isEmpty As Boolean = False
        For i = 0 To RowCount(dsTmp) - 1
            If GetDsValue(dsTmp, "LedgerCode", i).Trim = "" AndAlso GetDsValue(dsTmp, "SubCode", i).Trim <> "LINE" Then
                cls00Connection.UpdateData("update m02SoDet set EC='IL' where code=" & GetDsValue(dsTmp, "code", i))
                isEmpty = True
            End If

            If vppIEatValidVoucher Then
                If GetDsValue(dsTmp, "SubCode", i) = "PVOU" Then
                    If m33OrderConfirmation_CheckInvalidVoucher(GetDsValue(dsTmp, "RefType", i), GetDsValue(dsTmp, "SONumber", i), "POST") Then
                        Exit Function
                    End If
                End If
            End If
        Next
        dsTmp.Clear()
        dsTmp.Dispose()

        If isEmpty = True Then
            If pPrompt Then MsgBox("Can not [Post Account]! Invalid Ledger.")
            Exit Function
        End If

        If GetDsValue(ds, "ASt").ToUpper = "P" Then
            If pPrompt Then MsgBox("This Order Already Post Account")
            Exit Function
        End If
        ''Checking



        If pPrompt Then
            If MsgBox("Are you sure that you want to " & Chr(13) & Chr(13) &
                                "[POST ACCOUNT] for Order No " & GetDsValue(ds, "SoNumber") & "?",
                                vbYesNo + vbDefaultButton1) = vbNo Then Exit Function
        End If
        Dim Trcomm = "Post Account; Bill Status-" & GetDsValue(ds, "BillStatus").ToUpper &
                    "; Post Status-" & GetDsValue(ds, "PostStatus").ToUpper &
                    "; Account Status-" & GetDsValue(ds, "PostStatus").ToUpper
        pInsertBeginTransaction(GetDsValue(ds, "SONumber"), Trcomm)


        Dim isReceipt As Boolean = False, receiptDate As String = "", paymentType As String = "", bankID As String = "", chequeRef As String = "", chequeAmt As Decimal = 0
        Dim strSoNumberList As String = ""

        vpError = True

        If pPrompt Then
            Dim f33OrderConfirmationPAInvoiceDate As New f33OrderConfirmationPAInvoiceDate
            If vppSetInvoiceDateSameasEventDate And IsDate(GetDsValue(ds, "EventDate")) Then
                f33OrderConfirmationPAInvoiceDate.mskInvoiceDate.Text = CDate(GetDsValue(ds, "EventDate")).ToString("dd/MM/yyyy")
            Else
                f33OrderConfirmationPAInvoiceDate.mskInvoiceDate.Text = Today.ToString("dd/MM/yyyy")
            End If

            f33OrderConfirmationPAInvoiceDate.txtPaymentType.Text = GetDsValue(ds, "PayType")
            f33OrderConfirmationPAInvoiceDate.vRefCustCode = GetDsValue(ds, "CustCode")
            f33OrderConfirmationPAInvoiceDate.vCode = GetDsValue(ds, "Code")
            f33OrderConfirmationPAInvoiceDate.vSubCompany = GetDsValue(ds, "CompanyGroup")
            f33OrderConfirmationPAInvoiceDate.ShowDialog()
            If f33OrderConfirmationPAInvoiceDate.chkReceipt.Checked = True Then
                isReceipt = True
                receiptDate = f33OrderConfirmationPAInvoiceDate.mskReceiptDate.Text
                paymentType = f33OrderConfirmationPAInvoiceDate.txtPaymentType.Text
                bankID = f33OrderConfirmationPAInvoiceDate.txtBankID.Text
                chequeRef = f33OrderConfirmationPAInvoiceDate.txtCheque.Text
                chequeAmt = Val(f33OrderConfirmationPAInvoiceDate.txtChequeAmt.Text)
            End If

            strSoNumberList = f33OrderConfirmationPAInvoiceDate.strSoNumber

            f33OrderConfirmationPAInvoiceDate.Dispose()
            If vpError = True Then Exit Function
            invoiceDate = vpSearchItem1
        End If

        If vppUpdateAndPostAccount And pPrompt = False Then
            strSoNumberList = ""
            Dim dsSubOrder As DataSet = cls00Connection.getDataSet("SELECT * FROM m02SO WHERE MainSoNo=N'" & GetDsValue(ds, "SoNumber") & "' AND SoNumber <> MainSoNo")
            For i = 0 To RowCount(dsSubOrder) - 1
                strSoNumberList = strSoNumberList & "'" & GetDsValue(dsSubOrder, "SoNumber", i) & "',"
            Next
            strSoNumberList = strSoNumberList.TrimEnd(CChar(","))
        End If

        If IsDate(invoiceDate) Then
            If DateDiff(DateInterval.Day, Date.Parse(invoiceDate), New Date(1753, 1, 1)) >= 0 Then
                Throw New Exception("The invoice date must after 1/1/1753")
            End If
        End If

        Dim dsSales As New DataSet
        Dim intSqlCode As Integer
        Dim voucherNumber As String
        Dim calendarPeriod As String = cls00Regional.Period_Calendar(invoiceDate)
        Dim isSubCompany As Boolean = False
        Dim InvNoReverse As String
        InvNoReverse = GetDsValue(ds, "InvNoReverse")

        If cls00Regional.Period_ARLock(calendarPeriod) = "Y" Then
            MsgBox(calendarPeriod & " is lock")
            Exit Function
        End If
        Dim DB = cls00Connection.GetDataBaseFromNo(GetDsValue(ds, "SubCompany").Trim) 'to check subcompany is correct
        If GetDsValue(ds, "SubCompany").Trim <> "" And GetDsValue(ds, "SubCompany").Trim <> vpCompanyNo And DB <> "" Then

            Call pChangeCompanyDatabase(GetDsValue(ds, "SubCompany"))

            dsSales = cls00Connection.getDataSet("select * from m02Sales where VoucherNumber = '" & InvNoReverse & "' order by VoucherNumber")

            isSubCompany = True
        Else
            If DB = "" And GetDsValue(ds, "SubCompany") <> "" Then ' to auto process SubCompany is wrong 
                cls07Maintain.EventLog_Insert(vpStaffId, "ORDER CONFIRMATION", GetDsValue(ds, "SoNumber"), "POST ACCOUNT", Now, 0, 0, 0, GetDsValue(ds, "CustCode"), "SubCompany is " & GetDsValue(ds, "SubCompany") & ", Auto Update to null", GetDsValue(ds, "Code"))
                cls00Connection.UpdateData("update m02So set SubCompany='' where code=" & pCode)
                ds = cls00Connection.getDataSet("select * from m02SO where code=" & pCode)
            End If
            If Trim(strSoNumberList) <> "" Then
                dsSales = cls00Connection.getDataSet("select * from m02Sales where VoucherNumber in (Select InvNoReverse from m02SO where SoNumber in (" & strSoNumberList & " ) or code=" & pCode & ") order by VoucherNumber")
            Else
                dsSales = cls00Connection.getDataSet("select * from m02Sales where VoucherNumber in (Select InvNoReverse from m02SO where code=" & pCode & ") order by VoucherNumber")
            End If
        End If

        If RowCount(dsSales) > 0 Then
            intSqlCode = GetDsValue(dsSales, "code")
            voucherNumber = GetDsValue(dsSales, "VoucherNumber")

            If vppSalesDateRetention And IsDate(GetDsValue(dsSales, "SalesDate")) Then
                invoiceDate = CDate(GetDsValue(dsSales, "SalesDate")).ToString("dd/MM/yyyy")
                calendarPeriod = cls00Regional.Period_Calendar(invoiceDate)
                If cls00Regional.Period_ARLock(calendarPeriod) = "Y" Then
                    MsgBox(calendarPeriod & " is lock")
                    Exit Function
                End If
            End If
        Else
            intSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            If vppEatsGenerateInvoiceWOCalPeriod Then
                voucherNumber = cls00DocControl.DocControl_Add2(vppSlsInvDefPrefix, vppDocWidthArin)
            Else
                voucherNumber = cls00DocControl.DocControl_Add(vppSlsInvDefPrefix, vppDocWidthArin, calendarPeriod)
            End If
        End If

        If isSubCompany = True Then
            Call pChangeCompanyDatabase(vpCompanyNo)
            cls00Connection.UpdateData("update m02SO set ASt='P', InvNoReverse = '', InvNo = '" & Strings.Left(cls00Regional.String_Filter(voucherNumber), 25) & "' where code=" & pCode)

            If Trim(strSoNumberList) <> "" Then
                cls00Connection.UpdateData("update m02SO set InvNoReverse = '' where InvNoReverse= '" & cls00Regional.String_Filter(voucherNumber) & "' and SoNumber in (" & strSoNumberList & " ) ")
                cls00Connection.UpdateData("update m02SO set ASt='P', InvNoReverse = '', InvNo = '" & cls00Regional.String_Filter(voucherNumber) & "' where SoNumber in (" & strSoNumberList & " ) ")
            End If

            Call pChangeCompanyDatabase(GetDsValue(ds, "SubCompany"))
        Else
            cls00Connection.UpdateData("update m02SO set ASt='P', InvNoReverse = '', InvNo = '" & Strings.Left(cls00Regional.String_Filter(voucherNumber), 25) & "' where code=" & pCode)

            If Trim(strSoNumberList) <> "" Then
                cls00Connection.UpdateData("update m02SO set InvNoReverse = '' where InvNoReverse= '" & cls00Regional.String_Filter(voucherNumber) & "' and SoNumber in (" & strSoNumberList & " ) ")
                cls00Connection.UpdateData("update m02SO set ASt='P', InvNoReverse = '', InvNo = '" & cls00Regional.String_Filter(voucherNumber) & "' where SoNumber in (" & strSoNumberList & " ) ")
            End If
        End If

        If intSqlCode = 0 Then Exit Function
        Dim salesCode As Integer = intSqlCode

        Dim comments, deliveryAddress1, deliveryAddress2, deliveryAddress3, FaxNo, DelCountry As String
        comments = ""
        If GetDsValue(ds, "MenuID") <> "" And GetDsValue(ds, "MenuGroupID") <> "" Then
            Dim dsMenu As New DataSet
            dsMenu = cls00Connection.getDataSet("select MenuName from m33Menu where MenuGroupID=N'" & cls00Regional.String_Filter(GetDsValue(ds, "MenuGroupID")) & "' and MenuID=N'" & cls00Regional.String_Filter(GetDsValue(ds, "MenuID")) & "'")
            If RowCount(dsMenu) > 0 Then
                comments = GetDsValue(dsMenu, "MenuName")
            End If
            dsMenu.Dispose()
        End If
        comments = comments & " - "
        If IsDate(GetDsValue(ds, "EventDate")) Then comments = comments & CDate(GetDsValue(ds, "EventDate")).ToString("dd/MM/yyyy")
        comments = comments & " @ " & GetDsValue(ds, "EventTime") & " - " & Val(GetDsValue(ds, "NoPax")) & " pax"
        deliveryAddress1 = GetDsValue(ds, "CustDelAddress1")
        If GetDsValue(ds, "CustDelAddBuilding").Trim <> "" Then
            deliveryAddress2 = GetDsValue(ds, "CustDelAddBuilding") & vbCrLf & GetDsValue(ds, "CustDelAddStreet")
        Else
            deliveryAddress2 = GetDsValue(ds, "CustDelAddStreet")
        End If
        FaxNo = GetDsValue(ds, "CustDelFax")
        DelCountry = GetDsValue(ds, "CustDelAddCountry")
        If UCase(GetDsValue(ds, "CustDelAddCountry").Trim) = "SINGAPORE" Then
            deliveryAddress3 = GetDsValue(ds, "CustDelAddCity") & " " & GetDsValue(ds, "CustDelAddState") & " " & GetDsValue(ds, "CustDelAddCountry")
        Else
            deliveryAddress3 = GetDsValue(ds, "CustDelAddCountry")
        End If

        Dim strSql As String = "UPDATE m02Sales SET " &
                                   " PostStatus='O' , " &
                                   " Source='EATS' , " &
                                   " GlStatus='O' , " &
                                   " PaidStatus='O' , " &
                                   " ExchangeRate=1 , " &
                                   " DocType='ARIN' , " &
                                   " VoucherNumber=@VoucherNumber , " &
                                   " MainDetRef=@MainDetRef , " &
                                   " SalesDate=@SalesDate , " &
                                   " CalendarPeriod=@CalendarPeriod , " &
                                   " GlPeriod=@GlPeriod , " &
                                   " ContactType=@ContactType , " &
                                   " CustCode=@CustCode , " &
                                   " CustName=@CustName , " &
                                   " Currency=@Currency , " &
                                   " CustBranchCode=@CustBranchCode , " &
                                   " PONo=@PONo , " &
                                   " CustSourceFrom=@CustSourceFrom , " &
                                   " ReferenceOur=@ReferenceOur , " &
                                   " ReferenceYour=@ReferenceYour , " &
                                   " Comments=@Comments , " &
                                   " CustAttention=@CustAttention , " &
                                   " Terms=@Terms , " &
                                   " GstInclusive=@GstInclusive , " &
                                   " TermsDay=@TermsDay , " &
                                   " DueDate=@DueDate , " &
                                   " DeliveryAttention=@DeliveryAttention , " &
                                   " DeliveryContactNo=@DeliveryContactNo , " &
                                   " StaffCode=@StaffCode , " &
                                   " SupportCode=@SupportCode , " &
                                   " DeliveryAddress1=@DeliveryAddress1 , " &
                                   " DeliveryAddress2=@DeliveryAddress2 , " &
                                   " DeliveryAddress3=@DeliveryAddress3 , " &
                                    " FaxNo=@txtFaxNo , " &
                                    " DelCountry=@txtDelCountry , " &
                                   " CustAddBlock=@CustAddBlock , " &
                                   " CustAddNos=@CustAddNos , " &
                                   " CustAddFloor=@CustAddFloor , " &
                                   " CustAddUnit=@CustAddUnit , " &
                                   " CustAddress1=@CustAddress1 , " &
                                   " CustAddBuilding=@CustAddBuilding , " &
                                   " CustAddStreet=@CustAddStreet , " &
                                   " CustAddPostal=@CustAddPostal , " &
                                   " CustAddCity=@CustAddCity , " &
                                   " CustAddState=@CustAddState , " &
                                   " CustAddCountry=@CustAddCountry , " &
                                   " CustTelephone=@CustTelephone , " &
                                   " DelPostalCode=@DelPostalCode , " &
                                   " CustFax=@CustFax , " &
                                   " LedgerCode=@LedgerCode , " &
                                   " SalesGRP=@SalesGRP , " &
                                   " CompanyGroup=@CompanyGroup , " &
                                   " LocateGrp=@LocateGrp , " &
                                   " SubLedgerCode = @SubLedgerCode , " &
                                   " StaffId=@StaffId , " &
                                   " SequenceJump=@SequenceJump , " &
                                   " EntryDate=@EntryDate , " &
                                   " LastAddEditStaff=@LastAddEditStaff , " &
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
                                    " SourceCompany = '" & vpCompanyNo & "', " &
                                   " LastAddEdit=@LastAddEdit " &
                                   " WHERE Code = @Code "

        Try
            ' Establish Connection   
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()
            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02Sales", vpConnStr)
            ' Create Command  
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@VoucherNumber", SqlDbType.VarChar)).Value = Strings.Left(voucherNumber, 25)
            If Replace(strSoNumberList, "'", "") = GetDsValue(ds, "SoNumber") Then
                cmdSql.Parameters.Add(New SqlParameter("@MainDetRef", SqlDbType.VarChar)).Value = Strings.Left(GetDsValue(ds, "SoNumber"), 4000)
            Else
                cmdSql.Parameters.Add(New SqlParameter("@MainDetRef", SqlDbType.VarChar)).Value = Strings.Left(IIf(strSoNumberList <> "", strSoNumberList & ", " & GetDsValue(ds, "SoNumber"), GetDsValue(ds, "SoNumber")), 4000)
            End If
            cmdSql.Parameters.Add(New SqlParameter("@SalesDate", SqlDbType.DateTime)).Value = invoiceDate
            cmdSql.Parameters.Add(New SqlParameter("@CalendarPeriod", SqlDbType.VarChar)).Value = Strings.Left(calendarPeriod, 6)
            cmdSql.Parameters.Add(New SqlParameter("@GlPeriod", SqlDbType.VarChar)).Value = Strings.Left(cls00Regional.Period_Accounting(calendarPeriod), 6)
            cmdSql.Parameters.Add(New SqlParameter("@ContactType", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "ContactType"), 10)
            cmdSql.Parameters.Add(New SqlParameter("@CustCode", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustCode"), 25)
            cmdSql.Parameters.Add(New SqlParameter("@CustName", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustName"), 100)
            cmdSql.Parameters.Add(New SqlParameter("@Currency", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "Currency"), 20)
            cmdSql.Parameters.Add(New SqlParameter("@CustBranchCode", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustBranchCode"), 25)
            cmdSql.Parameters.Add(New SqlParameter("@PONo", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "PONo"), 30)
            cmdSql.Parameters.Add(New SqlParameter("@CustSourceFrom", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "DocType"), 10)
            cmdSql.Parameters.Add(New SqlParameter("@ReferenceOur", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "ReferenceOur"), 25)
            cmdSql.Parameters.Add(New SqlParameter("@ReferenceYour", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "ReferenceYour"), 25)
            cmdSql.Parameters.Add(New SqlParameter("@Comments", SqlDbType.NVarChar)).Value = Strings.Left(comments, 4000)
            cmdSql.Parameters.Add(New SqlParameter("@CustAttention", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAttention"), 100)
            cmdSql.Parameters.Add(New SqlParameter("@Terms", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "IncoTerm"), 15)
            Dim vTermDays As Decimal = 0
            If GetDsValue(ds, "IncoTerm").Trim <> "" Then
                Dim dsTerms As New DataSet
                dsTerms = cls00Connection.getDataSet("SELECT TERMSDAY  FROM m02Terms  where terms=N'" & cls00Regional.String_Filter(GetDsValue(ds, "IncoTerm")) & "'")
                If RowCount(dsTerms) > 0 Then
                    vTermDays = Val(GetDsValue(dsTerms, "TERMSDAY"))
                End If
                dsTerms.Dispose()
            End If

            cmdSql.Parameters.Add(New SqlParameter("@TermsDay", SqlDbType.Decimal)).Value = vTermDays
            cmdSql.Parameters.Add(New SqlParameter("@DueDate", SqlDbType.DateTime)).Value = (CDate(invoiceDate).AddDays(vTermDays)).ToString("dd/MM/yyyy")
            cmdSql.Parameters.Add(New SqlParameter("@DeliveryAttention", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustDelAtt"), 100)
            cmdSql.Parameters.Add(New SqlParameter("@StaffCode", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "InChargeCode"), 25)
            cmdSql.Parameters.Add(New SqlParameter("@SupportCode", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "SupportCode"), 25)
            cmdSql.Parameters.Add(New SqlParameter("@DeliveryAddress1", SqlDbType.NVarChar)).Value = Strings.Left(deliveryAddress1, 100)
            cmdSql.Parameters.Add(New SqlParameter("@DeliveryAddress2", SqlDbType.NVarChar)).Value = Strings.Left(deliveryAddress2, 100)
            cmdSql.Parameters.Add(New SqlParameter("@DeliveryAddress3", SqlDbType.NVarChar)).Value = Strings.Left(deliveryAddress3, 100)
            cmdSql.Parameters.Add(New SqlParameter("@txtFaxNo", SqlDbType.NVarChar)).Value = Strings.Left(FaxNo, 50)
            cmdSql.Parameters.Add(New SqlParameter("@txtDelCountry", SqlDbType.NVarChar)).Value = Strings.Left(DelCountry, 50)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddBlock", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddBlock"), 10)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddNos", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddNos"), 10)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddFloor", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddFloor"), 10)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddUnit", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddUnit"), 10)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddress1", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddress1"), 100)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddBuilding", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddBuilding"), 100)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddStreet", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddStreet"), 100)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddPostal", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddPostal"), 20)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddCity", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddCity"), 50)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddState", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddState"), 50)
            cmdSql.Parameters.Add(New SqlParameter("@CustAddCountry", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustAddCountry"), 50)
            cmdSql.Parameters.Add(New SqlParameter("@SequenceJump", SqlDbType.Decimal)).Value = Val(vppSlsInvJumpSeq)
            cmdSql.Parameters.Add(New SqlParameter("@GstInclusive", SqlDbType.Bit)).Value = If(GetDsValue(ds, "InlGst") = "", False, GetDsValue(ds, "InlGst"))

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

            Dim custTel, delContactNo As String

            custTel = ""
            delContactNo = ""
            If GetDsValue(ds, "CustTelephone").Trim <> "" Or GetDsValue(ds, "CustMobile").Trim <> "" Then
                If GetDsValue(ds, "CustTelephone").Trim <> "" Then
                    custTel = GetDsValue(ds, "CustTelephone").Trim
                End If
                If GetDsValue(ds, "CustMobile").Trim <> "" Then
                    If custTel <> "" Then
                        custTel = custTel & " / HP:" & GetDsValue(ds, "CustMobile").Trim
                    Else
                        custTel = "HP:" & GetDsValue(ds, "CustMobile").Trim
                    End If
                End If
            End If

            If GetDsValue(ds, "CustDelTelephone").Trim <> "" Or GetDsValue(ds, "CustDelMobile").Trim <> "" Then
                If GetDsValue(ds, "CustDelTelephone").Trim <> "" Then
                    delContactNo = "Tel:" & GetDsValue(ds, "CustDelTelephone").Trim
                End If
                If GetDsValue(ds, "CustDelMobile").Trim <> "" Then
                    If delContactNo <> "" Then
                        delContactNo = delContactNo & " / HP:" & GetDsValue(ds, "CustDelMobile").Trim
                    Else
                        delContactNo = "HP:" & GetDsValue(ds, "CustDelMobile").Trim
                    End If
                End If
            End If

            cmdSql.Parameters.Add(New SqlParameter("@CustTelephone", SqlDbType.NVarChar)).Value = Strings.Left(custTel, 50)
            cmdSql.Parameters.Add(New SqlParameter("@DeliveryContactNo", SqlDbType.NVarChar)).Value = Strings.Left(delContactNo, 50)
            cmdSql.Parameters.Add(New SqlParameter("@DelPostalCode", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustDelAddPostal"), 50)
            cmdSql.Parameters.Add(New SqlParameter("@CustFax", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CustFax"), 50)
            cmdSql.Parameters.Add(New SqlParameter("@SalesGRP", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "SalesGRP"), 20)
            cmdSql.Parameters.Add(New SqlParameter("@CompanyGroup", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "CompanyGroup"), pGetFieldLength(dsFieldLength, "CompanyGroup"))
            cmdSql.Parameters.Add(New SqlParameter("@LocateGrp", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(ds, "LocateGrp"), 20)
            cmdSql.Parameters.Add(New SqlParameter("@LedgerCode", SqlDbType.NVarChar)).Value = Strings.Left(cls00Common.pGetLedgerCodeFromSeparator(vppLedgerAr), 10)
            cmdSql.Parameters.Add(New SqlParameter("@SubLedgerCode", SqlDbType.NVarChar)).Value = Strings.Left(cls00Common.pGetSubLedgerCodeFromSeparator(vppLedgerAr), 10)
            cmdSql.Parameters.Add(New SqlParameter("@StaffId", SqlDbType.NVarChar)).Value = vpStaffId
            cmdSql.Parameters.Add(New SqlParameter("@EntryDate", SqlDbType.DateTime)).Value = Now
            cmdSql.Parameters.Add(New SqlParameter("@LastAddEditStaff", SqlDbType.NVarChar)).Value = vpStaffId
            cmdSql.Parameters.Add(New SqlParameter("@LastAddEdit", SqlDbType.DateTime)).Value = Now
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = intSqlCode

            cmdSql.ExecuteNonQuery()

            cls00Connection.UpdateData("update m02Sales Set DocuType='EATS', DocuCode='" & GetDsValue(ds, "Code") & "', DocuID='" & GetDsValue(ds, "SoNumber") & "' where Code=" & intSqlCode)

            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
            conn.Dispose()
            cmdSql.Dispose()

            Call cls00Common.pProcessNullFields("m02Sales", vpConnStr, "Code=" & intSqlCode)
        Catch ex As Exception
            If RowCount(ds) > 0 Then
                If voucherNumber IsNot Nothing Then
                    cls00Connection.UpdateData("DELETE FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(voucherNumber) & "'; DELETE FROM m02Sales WHERE VoucherNumber = '" & cls00Regional.String_Filter(voucherNumber) & "';")
                End If

                If isSubCompany = True Then
                    Call pChangeCompanyDatabase(vpCompanyNo)
                    cls00Connection.UpdateData("update m02SO set ASt='O', BillStatus = 'O', InvNoReverse = '" & cls00Regional.String_Filter(GetDsValue(ds, "InvNoReverse")) & "', InvNo = '' where code=" & pCode)

                    Call pChangeCompanyDatabase(GetDsValue(ds, "SubCompany"))
                Else
                    cls00Connection.UpdateData("update m02SO set ASt='O', BillStatus = 'O', InvNoReverse = '" & cls00Regional.String_Filter(GetDsValue(ds, "InvNoReverse")) & "', InvNo = '' where code=" & pCode)

                    If Trim(strSoNumberList) <> "" Then
                        cls00Connection.UpdateData("update m02SO set ASt='O', BillStatus = 'O', InvNoReverse = '" & cls00Regional.String_Filter(GetDsValue(ds, "InvNoReverse")) & "', InvNo = '' where SoNumber in (" & strSoNumberList & " ) ")
                    End If
                End If
            End If
            cls07Maintain.ErrorLog_Insert("EATS", 0, ex.Message, "POST-ACC Header ;Account Status=" & cls00Common.pGetFiledValue("m02SO", "Ast", "Code", GetDsValue(ds, "SONumber"), vpConnStr), GetDsValue(ds, "SoNumber"))
            Throw ex
        End Try

        Try
            Dim dsMultiSo As DataSet
            If GetDsValue(ds, "SubCompany").Trim <> "" And GetDsValue(ds, "SubCompany").Trim <> vpCompanyNo Then
                Call pChangeCompanyDatabase(vpCompanyNo)
                If Trim(strSoNumberList) <> "" Then
                    dsMultiSo = cls00Connection.getDataSet("select * from m02SO where SoNumber in (" & strSoNumberList & " ) ")
                Else
                    dsMultiSo = cls00Connection.getDataSet("select * from m02SO where SoNumber = '" & GetDsValue(ds, "SoNumber") & "' ")
                End If

                Call pChangeCompanyDatabase(GetDsValue(ds, "SubCompany"))
            Else
                If Trim(strSoNumberList) <> "" Then
                    dsMultiSo = cls00Connection.getDataSet("select * from m02SO where SoNumber in (" & strSoNumberList & " ) or code = " & Val(GetDsValue(ds, "Code")))
                Else
                    dsMultiSo = cls00Connection.getDataSet("select * from m02SO where code = " & Val(GetDsValue(ds, "Code")))
                End If
            End If

            Dim dsDet, dsTemp As New DataSet
            Dim RecvCodeList As List(Of String) = New List(Of String)

            For j = 0 To RowCount(dsMultiSo) - 1
                'check is that multi delivery record
                Dim Multi As Boolean

                If GetDsValue(ds, "SubCompany").Trim <> "" And GetDsValue(ds, "SubCompany").Trim <> vpCompanyNo Then
                    Call pChangeCompanyDatabase(vpCompanyNo)
                    If RowCount(dsMultiSo) > 1 Then
                        Multi = True
                        dsDet = cls00Connection.getDataSet("select A.*,B.AvgCost from m02SODet A left join m14Stock B on A.RefType=B.StockID  where (A.SONumber In (select SONumber from m02SO where SONumber=N'" & cls00Regional.String_Filter(GetDsValue(dsMultiSo, "SONumber", j)) & "') And A.NoDel <> 0 ) OR (A.SONumber=N'" & cls00Regional.String_Filter(GetDsValue(dsMultiSo, "SONumber", j)) & "') order by A.Sequence")
                    Else
                        Multi = False
                        dsDet = cls00Connection.getDataSet("select A.*,B.AvgCost from m02SODet A left join m14Stock B on A.RefType=B.StockID  where A.SONumber=N'" & cls00Regional.String_Filter(GetDsValue(dsMultiSo, "SONumber", j)) & "'   order by A.Sequence")
                    End If

                    Call pChangeCompanyDatabase(GetDsValue(ds, "SubCompany"))
                Else
                    If RowCount(dsMultiSo) > 1 Then
                        Multi = True
                        dsDet = cls00Connection.getDataSet("select A.*,B.AvgCost from m02SODet A left join m14Stock B on A.RefType=B.StockID  where (A.SONumber In (select SONumber from m02SO where SONumber=N'" & cls00Regional.String_Filter(GetDsValue(dsMultiSo, "SONumber", j)) & "') And A.NoDel <> 0 ) OR (A.SONumber=N'" & cls00Regional.String_Filter(GetDsValue(dsMultiSo, "SONumber", j)) & "') order by A.Sequence")
                    Else
                        Multi = False
                        dsDet = cls00Connection.getDataSet("select A.*,B.AvgCost from m02SODet A left join m14Stock B on A.RefType=B.StockID  where A.SONumber=N'" & cls00Regional.String_Filter(GetDsValue(dsMultiSo, "SONumber", j)) & "'   order by A.Sequence")
                    End If
                End If

                If RowCount(dsDet) <= 0 Then Exit Function

                Dim strSubCode As String = "", strRefType As String = "", strCostCode As String = "",
                    strItemCode As String = "", strSubType As String = "", strMainRefCode As String = "",
                    strGst As String = "", strSubLedgerCode As String = "", strLedgerCode As String = "", strLedgerName As String = "",
                    strSONumber As String = "", strDescription As String = "", strComments As String = "", strUnitMs As String = "",
                    strCurrency As String = "", strSequence As String = "", strSqlInsert As String = "", strMenuOrderID As String = "",
                    SchDeliveryDate As String = "", strDepoContraRecvNo As String = ""
                Dim dblDiscP As Decimal = 0, dblGstRate As Decimal = 0, dblCostValue As Decimal = 0, dblAvgCost As Decimal = 0, dblExchangeRate As Decimal = 0,
                    dblQuantity As Decimal = 0, dblUnitOriginal As Decimal = 0, dblValueOriginal As Decimal = 0, dblGSTOriginal As Decimal = 0,
                    dblAppliedOriginal As Decimal = 0, dblUnitBase As Decimal = 0, dblValueBase As Decimal = 0, dblTaxBase As Decimal = 0,
                    dblGSTBase As Decimal = 0, dblAppliedBase As Decimal = 0

                Dim intSoCode As Integer = 0
                strSONumber = GetDsValue(dsMultiSo, "SoNumber", j)
                SchDeliveryDate = GetDsValue(dsMultiSo, "DeliveryDate", j)
                strDepoContraRecvNo = GetDsValue(dsMultiSo, "DepoContraRecvNo", j)
                If IsDate(SchDeliveryDate) Then
                    SchDeliveryDate = CDate(SchDeliveryDate).ToString("dd/MM/yyyy")
                    If IsDate(SchDeliveryDate & " " & GetDsValue(dsMultiSo, "DeliveryTime", j)) Then
                        SchDeliveryDate = SchDeliveryDate & " " & GetDsValue(dsMultiSo, "DeliveryTime", j)
                    End If

                    SchDeliveryDate = "CONVERT(DATETIME, '" & SchDeliveryDate & "', 103)"
                Else
                    SchDeliveryDate = "NULL"
                End If

                For i = 0 To RowCount(dsDet) - 1

                    If Multi = True Then
                        strSONumber = GetDsValue(dsDet, "SoNumber", i)
                    Else
                        strSONumber = GetDsValue(dsMultiSo, "SoNumber", j)
                    End If
                    strSubCode = GetDsValue(dsDet, "SubCode", i)
                    strRefType = GetDsValue(dsDet, "RefType", i)
                    strCostCode = GetDsValue(dsDet, "MenuGroupID", i)
                    strItemCode = GetDsValue(dsDet, "MainRefCode", i)
                    strSubType = GetDsValue(dsDet, "SubType", i)
                    intSoCode = Val(GetDsValue(dsDet, "code", i))
                    dblDiscP = Val(GetDsValue(dsDet, "DiscP", i))

                    strMainRefCode = ""
                    dblAvgCost = Val(GetDsValue(dsDet, "AvgCost", i))

                    strLedgerCode = ""
                    strSubLedgerCode = ""
                    strLedgerName = ""
                    strLedgerCode = GetDsValue(dsDet, "LedgerCode", i)
                    If strSubCode = "EATS" Then
                        strSubLedgerCode = GetDsValue(dsDet, "subLedgerCode", i)
                        strDescription = GetDsValue(dsDet, "Description", i)
                    Else
                        strSubLedgerCode = GetDsValue(dsDet, "subLedgerCode", i)
                        strLedgerName = GetDsValue(dsDet, "LedgerName", i)
                        strDescription = GetDsValue(dsDet, "Description", i)
                    End If

                    If vppGstRegNos.Trim <> "" Then
                        If strLedgerCode.Trim <> "" Then
                            Dim dsCOA As DataSet = cls00Connection.getDataSet("select Gst,LedgerName from m02ChartOfAccounts where LedgerCode=N'" & cls00Regional.String_Filter(strLedgerCode) & "'")
                            If RowCount(dsCOA) > 0 Then
                                strGst = GetDsValue(dsCOA, "Gst")
                                dblGstRate = Format2Value(cls00Common.pGetFiledValue("m01TaxType", "TaxRatePct", "TaxType", strGst, vpConnStr))
                            End If
                            dsCOA.Clear()
                            dsCOA.Dispose()
                        End If
                    Else
                        strGst = ""
                        dblGstRate = 0
                    End If

                    strComments = GetDsValue(dsDet, "Comments", i)
                    strUnitMs = GetDsValue(dsDet, "UnitMs", i)
                    strCurrency = GetDsValue(dsDet, "Currency", i)

                    If strCurrency <> vppCurrBase Then
                        dblExchangeRate = cls00Regional.Currency_Rate(strCurrency,
                    Val(Strings.Left(calendarPeriod, 4)), Val(Strings.Right(calendarPeriod, 2)), Today.ToString("dd/MM/yyyy"))
                        If Val(dblExchangeRate) = 0 Then dblExchangeRate = 1
                    Else
                        dblExchangeRate = 1
                    End If

                    dblDiscP = Val(GetDsValue(dsDet, "DiscP", i))
                    dblQuantity = Val(GetDsValue(dsDet, "QuantityOrder", i)) - Val(GetDsValue(dsDet, "QuantityBill", i))
                    dblUnitOriginal = Val(GetDsValue(dsDet, "UnitOriginal", i))

                    Dim incluGst As Boolean = False
                    If GetDsValue(dsDet, "InlGST", i) <> "" Then
                        incluGst = GetDsValue(dsDet, "InlGST", i)
                    End If
                    If incluGst Then
                        dblValueOriginal = cls00Regional.Number_Round(dblQuantity * dblUnitOriginal * (1 - dblDiscP / 100) / (1 + dblGstRate / 100), 2)
                    Else
                        dblValueOriginal = cls00Regional.Number_Round(dblQuantity * dblUnitOriginal * (1 - dblDiscP / 100), 2)
                    End If

                    If incluGst = True Then
                        dblAppliedOriginal = cls00Regional.Number_Round(dblUnitOriginal * dblQuantity * (1 - dblDiscP / 100), 2)
                        dblGSTOriginal = dblAppliedOriginal - dblValueOriginal
                    Else
                        dblGSTOriginal = cls00Regional.Number_Round(dblValueOriginal * dblGstRate / 100, 2)
                        dblAppliedOriginal = dblValueOriginal + dblGSTOriginal
                    End If

                    Dim seqPrefix As String = ""
                    Dim seqSuffix As String = ""
                    If Multi Then
                        If Val(Replace(GetDsValue(dsDet, "Sequence", i), "-", "")) > 0 AndAlso Val(Replace(GetDsValue(dsDet, "Sequence", i), "-", "")) <= 999999 Then
                            seqPrefix = Strings.Left((j + 1).ToString & "0" & Val(Strings.Left(GetDsValue(dsDet, "Sequence", i), 3) - 100), 3)
                            seqSuffix = Strings.Right(GetDsValue(dsDet, "Sequence", i), 3)
                            strSequence = seqPrefix & "-" & seqSuffix
                        Else
                            Dim seqJump As Integer = 10
                            Using dsMaxSeq = cls00Connection.getDataSet("SELECT MAX(CAST(REPLACE(Sequence,'-','') AS DECIMAL(18,0))) as M 
                                              FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(voucherNumber) & "' ", vpConnStr)
                                If RowCount(dsMaxSeq) > 0 Then
                                    strSequence = Format(Val(GetDsValue(dsMaxSeq, "M")) + seqJump, "000-000")
                                Else
                                    strSequence = (j + 1).ToString & "00-" & (i * seqJump).ToString("000")
                                End If
                            End Using
                        End If
                    Else
                        strSequence = GetDsValue(dsDet, "Sequence", i)
                    End If

                    dblTaxBase = cls00Regional.Number_Round(dblValueOriginal * dblExchangeRate, 2)

                    dblValueBase = dblTaxBase
                    dblGSTBase = cls00Regional.Number_Round(dblGSTOriginal * dblExchangeRate, 2)
                    If incluGst Then
                        dblAppliedBase = cls00Regional.Number_Round(dblAppliedOriginal * dblExchangeRate, 2)
                    Else
                        dblAppliedBase = dblValueBase + dblGSTBase
                    End If
                    dblCostValue = dblAvgCost * dblQuantity
                    voucherNumber = cls00Regional.String_Filter(Strings.Left(voucherNumber, 25))
                    strSubCode = cls00Regional.String_Filter(Strings.Left(strSubCode, 4))
                    strRefType = cls00Regional.String_Filter(Strings.Left(strRefType, 25))
                    strCostCode = cls00Regional.String_Filter(Strings.Left(strCostCode, 50))
                    strItemCode = cls00Regional.String_Filter(Strings.Left(strItemCode, 50))
                    strSubType = cls00Regional.String_Filter(Strings.Left(strSubType, 10))
                    strMainRefCode = cls00Regional.String_Filter(Strings.Left(strMainRefCode, 30))
                    strGst = cls00Regional.String_Filter(Strings.Left(strGst, 10))
                    strSubLedgerCode = cls00Regional.String_Filter(Strings.Left(strSubLedgerCode, 6))
                    strLedgerCode = cls00Regional.String_Filter(Strings.Left(strLedgerCode, 10))
                    strLedgerName = cls00Regional.String_Filter(Strings.Left(strLedgerName, 100))
                    strSONumber = cls00Regional.String_Filter(Strings.Left(strSONumber, 25))
                    strDescription = cls00Regional.String_Filter(strDescription)
                    strComments = cls00Regional.String_Filter(Strings.Left(strComments, 2000))
                    strUnitMs = cls00Regional.String_Filter(Strings.Left(strUnitMs, 50))
                    strCurrency = cls00Regional.String_Filter(Strings.Left(strCurrency, 20))
                    strSequence = cls00Regional.String_Filter(Strings.Left(strSequence, 7))
                    strMenuOrderID = cls00Regional.String_Filter(Strings.Left(GetDsValue(dsDet, "menuorderID", i), 25))
                    vSOnumber = strSONumber
                    If incluGst = False Then dblUnitOriginal = dblUnitOriginal * ((100 + dblGstRate) / 100)
                    dblUnitBase = cls00Regional.Number_Round(dblUnitOriginal * dblExchangeRate, 2)
                    strSqlInsert = "INSERT INTO m02SalesDet (VoucherNumber,SubCode,RefType,CostCode,ItemCode,SubType,SoCode,DiscP,MainRefCode,Gst,CostValue,SubLedgerCode," _
                        & "LedgerCode,LedgerName,GstRate,SONumber,Description,Comments,UnitMs,Currency,ExchangeRate,Quantity,UnitOriginal,ValueOriginal," _
                        & "GSTOriginal,AppliedOriginal,Sequence,UnitBase,ValueBase,TaxBase,GSTBase,AppliedBase,AvgCost,menuorderID,SchDeliveryDate) VALUES (" _
                        & "N'" & voucherNumber & "',N'" & strSubCode & "',N'" & strRefType & "',N'" & Strings.Left(strCostCode, 50) & "',N'" & Strings.Left(strItemCode, 50) & "',N'" & Strings.Left(strSubType, 10) & "'," _
                        & "'" & intSoCode & "'," & dblDiscP & ",N'" & strMainRefCode & "',N'" & strGst & "'," & dblCostValue & ",N'" & strSubLedgerCode & "'," _
                        & "N'" & strLedgerCode & "',N'" & strLedgerName & "'," & dblGstRate & ",N'" & strSONumber & "',N'" & strDescription & "',N'" & strComments & "'," _
                        & "N'" & strUnitMs & "',N'" & strCurrency & "'," & dblExchangeRate & "," & dblQuantity & "," & dblUnitOriginal & "," _
                        & dblValueOriginal & "," & dblGSTOriginal & "," & dblAppliedOriginal & ",N'" & strSequence & "'," & dblUnitBase & "," & dblValueBase & "," _
                        & dblTaxBase & "," & dblGSTBase & "," & dblAppliedBase & "," & dblAvgCost & ",N'" & strMenuOrderID & "'," & SchDeliveryDate & ")"

                    If cls00Connection.UpdateData(strSqlInsert, vpConnStr) = False Then
                        MsgBox("Error Inserting Record. Please Check Connection")
                    Else
                        dsTemp = cls00Connection.getDataSet("select code from m02SalesDet where VoucherNumber='" & cls00Regional.String_Filter(voucherNumber) & "' order by code desc")
                        If RowCount(dsTemp) > 0 Then Call cls00Common.pProcessNullFields("m02SalesDet", vpConnStr, "Code=" & Val(GetDsValue(dsTemp, "code")))
                    End If

                Next i
                'insert deposit details
                Dim sqlDepo = "with depoTrans as (Select DepositNo, SUM(ISNULL(DebitBase, 0) - ISNULL(CreditBase, 0)) DepoAmt , TransRef 
                                                  from m02DepositTrans where PostStatus = 'P' Group by DepositNo , TransRef  )
                                SELECT 	(Select Top 1 BankID From m02Recv where VoucherNumber = B.TransRef )   BankID  , A.*,B.DepoAmt FROM m02Deposit A LEFT JOIN depoTrans B
	                                ON A.DepositNo = B.DepositNo
                                WHERE A.DocRef = '" & strSONumber & "' and B.DepoAmt<>0"
                Using dsDepo = cls00Connection.getDataSet(sqlDepo)
                    If RowCount(dsDepo) > 0 Then
                        Dim RecvCode As Integer = 0
                        m33OrderConfirmation_Recv_Depo(voucherNumber, "CONTRA", "", "CONTRA", chequeAmt, invoiceDate, GetDsValue(ds, "ContactType"), GetDsValue(ds, "CustCode"),
                                                  GetDsValue(ds, "CustName"), pPrompt, dsDepo, dblExchangeRate, strSONumber, RecvCode)
                        RecvCodeList.Add(RecvCode)
                    End If
                End Using

            Next j

            cls00Common.pProcessNullFields("m02SalesDet", vpConnStr, " VoucherNumber = '" & voucherNumber & "' ")
            cls00Common.pProcessNullFields("m02Sales", vpConnStr, " VoucherNumber = '" & voucherNumber & "' ")

            Call cls02Sales.UpdateHeaderBASE_GST(voucherNumber)
            Call cls02GL.UpdateHeader(voucherNumber, "ARIN")

            If cls00Regional.Period_ARLock(calendarPeriod) = "Y" Then
                If pPrompt Then MsgBox(calendarPeriod & " is lock")
                Exit Function
            End If
            M02SALES_UPDATE(intSqlCode, "", False)


            For i = 0 To RecvCodeList.Count - 1
                Call cls02Recv.m02Recv_Update_NoPrompt(RecvCodeList(i), False)
            Next


            If isReceipt = True Then
                m33OrderConfirmation_Recv(voucherNumber, paymentType, bankID, chequeRef, chequeAmt, receiptDate, GetDsValue(ds, "ContactType"), GetDsValue(ds, "CustCode"), GetDsValue(ds, "CustName"), pPrompt, vSOnumber)
            End If

            If GetDsValue(ds, "SubCompany").Trim <> "" And GetDsValue(ds, "SubCompany").Trim <> vpCompanyNo Then

            Else
                If pPrompt Then
                    If vpSec0207Print = True Then
                        If MsgBox("Do you want to [PRINT] Sales Invoice " & voucherNumber & " ?", MsgBoxStyle.YesNo + MsgBoxStyle.DefaultButton2) = MsgBoxResult.Yes Then
                            Call M02SALES_PRINT(salesCode, pPrompt)
                        End If
                    End If
                End If
            End If

            Call pChangeCompanyDatabase(vpCompanyNo)

            m33OrderConfirmation_PostAccount = voucherNumber
            dsDet.Dispose()
        Catch ex As Exception
            If RowCount(ds) > 0 Then
                If voucherNumber IsNot Nothing Then
                    cls00Connection.UpdateData("DELETE FROM m02SalesDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(voucherNumber) & "'; DELETE FROM m02Sales WHERE VoucherNumber = '" & cls00Regional.String_Filter(voucherNumber) & "';")
                End If

                If isSubCompany = True Then
                    Call pChangeCompanyDatabase(vpCompanyNo)
                    cls00Connection.UpdateData("update m02SO set ASt='O', BillStatus = 'O', InvNoReverse = '" & cls00Regional.String_Filter(GetDsValue(ds, "InvNoReverse")) & "', InvNo = '' where code=" & pCode)

                    Call pChangeCompanyDatabase(GetDsValue(ds, "SubCompany"))
                Else
                    cls00Connection.UpdateData("update m02SO set ASt='O', BillStatus = 'O', InvNoReverse = '" & cls00Regional.String_Filter(GetDsValue(ds, "InvNoReverse")) & "', InvNo = '' where code=" & pCode)

                    If Trim(strSoNumberList) <> "" Then
                        cls00Connection.UpdateData("update m02SO set ASt='O', BillStatus = 'O', InvNoReverse = '" & cls00Regional.String_Filter(GetDsValue(ds, "InvNoReverse")) & "', InvNo = '' where SoNumber in (" & strSoNumberList & " ) ")
                    End If
                End If
            End If
            cls07Maintain.ErrorLog_Insert("EATS", 0, ex.Message, "POST-ACC Details ;Account Status=" & cls00Common.pGetFiledValue("m02SO", "Ast", "Code", GetDsValue(ds, "SONumber"), vpConnStr), GetDsValue(ds, "SoNumber"))
            Throw ex
        End Try
        If vppSysEventLog = "Y" Then
            Dim comm = voucherNumber &
                "; Status=" & cls00Common.pGetFiledValue("m02SO", "PostStatus", "SONumber", GetDsValue(ds, "SONumber"), vpConnStr) &
                "; Account Status=" & cls00Common.pGetFiledValue("m02SO", "Ast", "SONumber", GetDsValue(ds, "SONumber"), vpConnStr)
            Call cls07Maintain.EventLog_Insert(vpStaffId, "ORDER CONFIRMATION", GetDsValue(ds, "SoNumber"), "POST ACCOUNT", Now, 0, 0, 0, GetDsValue(ds, "CustCode"), comm, GetDsValue(ds, "Code"))
        End If
        ds.Dispose()
    End Function

    Public Function pChangeCompanyDatabase(ByVal pCompany As String) As Boolean
        Try
            cls00Connection.setConnStr(vpSqlServer, Trim(pCompany))
            vpConnStr = vpConnStrComp
            vpSqlDatabase = vpSqlDatabaseComp
            vppPeriodCurrent = cls07Parameter.Parameter_Retrieve("PERIOD-CURRENT")
            vppGstSrRate = Val(cls07Parameter.Parameter_Retrieve("GST-SR-RATE"))
            vppSlsInvDefPrefix = UCase(cls07Parameter.Parameter_Retrieve("SLSINV-DEF-PREFIX"))
            vppDocWidthArin = IIf(cls07Parameter.Parameter_Retrieve("DOC-WIDTH-ARIN") = "", 6, Val(cls07Parameter.Parameter_Retrieve("DOC-WIDTH-ARIN")))
            vppSlsInvJumpSeq = cls07Parameter.Parameter_Retrieve("SLSINV-JUMP-SEQ")
            vppCurrAr = cls07Parameter.Parameter_Retrieve("CURR-AR")
            vppLedgerAr = cls07Parameter.Parameter_Retrieve("LEDGER-AR")

            If cls02GL.LedgerCode_Exist(cls00Common.pGetLedgerCodeFromSeparator(vppLedgerAr)) = False Then
                vppLedgerAr = ""
            End If
            vppGstRegNos = cls07Parameter.Parameter_Retrieve("GST-REG-NOS")

            pChangeCompanyDatabase = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub M02SALES_PRINT(ByVal PCODE As String, ByVal pPrompt As Boolean)
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSet("select * from m02sales where code=" & PCODE)
        If RowCount(DsTemp) <= 0 Then Exit Sub
        Try
            Dim LScounter As String
            vppSlsInvPrtCntr = UCase(cls07Parameter.Parameter_Retrieve("SLSINV-PRT-CNTR"))
            LScounter = Val(cls02Sales.GetSalesPrintCounter(GetDsValue(DsTemp, "VoucherNumber")))
            If vppSlsInvPrtCntr >= 1 Then
                If vppSlsInvPrtCntr = 2 AndAlso LScounter > 0 Then
                    If pPrompt Then
                        Dim f00SecurityCheck As New f00SecurityCheck
                        f00SecurityCheck.lblParameter.Text = "SALES"
                        f00SecurityCheck.ShowDialog()
                        If vpError = True Then Exit Sub
                    End If
                End If
                LScounter = LScounter + 1
                cls00Connection.UpdateData("UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', PrintCounter = '" & LScounter & "' WHERE VoucherNumber = '" & cls00Regional.String_Filter(GetDsValue(DsTemp, "VoucherNumber")) & "' ")
            End If


            Select Case GetDsValue(DsTemp, "PostStatus")
                Case "O"
                    If vpSec0207PrintOpen = False Then
                        Call MsgBox("Not Allowed to Print Status = 'O'!", vbCritical)
                        Exit Sub
                    End If
                Case "P"
                    If vpSec0207PrintPost = False Then
                        Call MsgBox("Not Allowed to Print Status = 'P'!", vbCritical)
                        Exit Sub
                    End If
                Case Else
                    If vpSec0207PrintOthers = False Then
                        Call MsgBox("Not Allowed to Print Status = Others !", vbCritical)
                        Exit Sub
                    End If
            End Select

            Call cls02Sales.Print_ARIN(GetDsValue(DsTemp, "VoucherNumber"))
            DsTemp.Clear()
            DsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function m33OrderConfirmation_Recv(ByVal pVoucherNumber As String, ByVal pPaymentType As String, ByVal pBankID As String, ByVal pChequeRef As String, ByVal pChequeAmt As Decimal, ByVal pReceiptDate As String,
                                               ByVal pContactType As String, ByVal pCustCode As String, ByVal pCustName As String, ByVal pPrompt As Boolean, ByVal pSoNumber As String) As Boolean
        m33OrderConfirmation_Recv = False
        Dim TempConnStr = vpConnStr
        Try
            If vpMod3344 Then 'Order Use Company Group Prefix
                Dim dsCompanyNo = cls00Connection.getDataSet("SELECT m01CompanyGroup.CompanyNo from m02Sales INNER JOIN m01CompanyGroup on m02Sales.CompanyGroup=m01CompanyGroup.CompanyGroup where m02Sales.VoucherNumber='" & pVoucherNumber & "'")
                If RowCount(dsCompanyNo) = 0 Then Exit Function
                pChangeCompanyDatabase(GetDsValue(dsCompanyNo, "CompanyNo"))
            End If
            Dim intSqlCode As Integer = cls02Recv.InitSqlCode("m02Recv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            If intSqlCode = 0 Then Exit Function
            Dim recvCode As Integer = intSqlCode
            pPaymentType = Strings.Left(cls00Regional.String_Filter(pPaymentType), 20)
            pBankID = Strings.Left(cls00Regional.String_Filter(pBankID), 10)
            pChequeRef = Strings.Left(cls00Regional.String_Filter(pChequeRef), 20)
            Dim calendarPeriod As String = ""
            Dim glPeriod As String = ""
            If vppPeriodCurrent = "" Then
                calendarPeriod = cls00Regional.Period_Calendar(pReceiptDate)
            Else
                calendarPeriod = vppPeriodCurrent
            End If
            If calendarPeriod <> "" Then glPeriod = cls00Regional.Period_Accounting(calendarPeriod)

            Dim recvVoucherNumber As String = ""
            If cls02bank.m02Bank_WithCalPeriod("RECV", "") = True Then
                recvVoucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("RECV", pBankID), vppDocWidthRecv, calendarPeriod)
            Else
                recvVoucherNumber = cls00DocControl.DocControl_Add2(cls02bank.Bank_Prefix("RECV", pBankID), vppDocWidthRecv)
            End If
            recvVoucherNumber = cls00Regional.String_Filter(recvVoucherNumber)

            cls00Connection.UpdateData("update m02Recv set  PostStatus='O',GlStatus='O',BankStatus='O',FS='O',VoucherNumber=N'" & recvVoucherNumber & "',  CalendarPeriod=N'" & calendarPeriod & "',GlPeriod='" & glPeriod & "',ChequeCurrency='" & cls00Common.pGetFiledValue("m02Bank", "Currency", "BankID", pBankID, vpConnStr) & "',ExchangeRate=1,BankExchangeRate=1,BaseAmount=" & pChequeAmt & ",AppliedBase=" & pChequeAmt & ",ReceiptDate= " & cls00Regional.String_SQLDate(pReceiptDate) & " ,ChequeDate= " & cls00Regional.String_SQLDate(pReceiptDate) & " ,PaymentType=N'" & pPaymentType & "',BankId=N'" & pBankID & "',Cheque=N'" & pChequeRef & "',ChequeAmount=" & pChequeAmt & ",BankAmount=" & pChequeAmt & ",ContactTypeAcc=N'" & pContactType & "',ContactType=N'" & pContactType & "',CustomerCodeAcc=N'" & pCustCode & "',CustomerCode=N'" & pCustCode & "',ReceiptFromAcc=N'" & pCustName & "',ReceiptFrom=N'" & pCustName & "' , Source = 'Order', SourceRef = '" & pSoNumber & "', sourceSQLID = '" & cls00Common.pGetSqlCode("m02so", "sonumber", pSoNumber, vpConnStr) & "'      where code=" & intSqlCode)

            Dim desc As String = Strings.Left(cls00Regional.String_Filter(pChequeRef & " for Inv: " & pVoucherNumber), 500)

            intSqlCode = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCode = 0 Then Exit Function
            cls00Connection.UpdateData("update m02RecvDet set VoucherNumber=N'" & recvVoucherNumber & "',   SubCode='ARIN',GST='NA',GstRate=0,Quantity=1,ExchangeRate=1,ExchangePL=0,GstOriginal=0,Gstbase=0, " _
                                       & " BalanceOriginal=0,BalanceBase=0,Description =N'" & desc & "',RefType=N'" & pVoucherNumber & "' ,TaxBase=" & pChequeAmt & ",UnitOriginal=" & pChequeAmt & ",UnitBase=" & pChequeAmt _
                                       & ",ValueOriginal=" & pChequeAmt & ",ValueBase=" & pChequeAmt & ",AppliedOriginal=" & pChequeAmt & ",AppliedBase=" & pChequeAmt _
                                       & ",LedgerCode=N'" & Strings.Left(cls00Regional.String_Filter(cls00Common.pGetLedgerCodeFromSeparator(vppLedgerAr)), 10) _
                                       & "', SubLedgerCode = N'" & Strings.Left(cls00Common.pGetSubLedgerCodeFromSeparator(vppLedgerAr), 10) & "' where code=" & intSqlCode)

            If cls00Regional.Period_RVLOCK(calendarPeriod) = "Y" Then
                If pPrompt Then
                    MsgBox(calendarPeriod & " is lock")
                End If
                Exit Function
            End If

            cls00Common.pProcessNullFields("m02RecvDet", vpConnStr, " VoucherNumber = '" & recvVoucherNumber & "' ")
            cls00Common.pProcessNullFields("m02Recv", vpConnStr, " VoucherNumber = '" & recvVoucherNumber & "' ")

            Call cls02Recv.m02Recv_Update_NoPrompt(recvCode, False)
            pChangeCompanyDatabase(vpCompanyNo)
            m33OrderConfirmation_Recv = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function m33OrderConfirmation_Recv_Depo(ByVal pVoucherNumber As String, ByVal pPaymentType As String, ByVal pBankID As String, ByVal pChequeRef As String, ByVal pChequeAmt As Decimal,
                                                   ByVal pReceiptDate As String, ByVal pContactType As String, ByVal pCustCode As String, ByVal pCustName As String, ByVal pPrompt As Boolean,
                                                   ByVal dsDepo As DataSet, ByVal dblExchangeRate As Double, ByVal pSONumber As String, ByRef pRecvCode As Integer) As Boolean
        m33OrderConfirmation_Recv_Depo = False
        Try
            Dim Commments = "CONTRA " & GetDsValue(dsDepo, "depositno") & " FOR " & pSONumber & " / " & pVoucherNumber
            Dim recvVoucherNumber As String = "", DepoContraRecv = ""
            Using dsso = cls00Connection.getDataSet("Select * from m02so where sonumber = '" & pSONumber & "'")
                If RowCount(dsso) > 0 Then
                    DepoContraRecv = GetDsValue(dsso, "DepoContraRecvNo")
                End If
            End Using

            Dim intSqlCode As Integer
            If DepoContraRecv = "" Then
                intSqlCode = cls02Recv.InitSqlCode("m02Recv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            Else
                intSqlCode = cls00Common.pGetFiledValue("m02recv", "Code", "Vouchernumber", DepoContraRecv, vpConnStr)
                recvVoucherNumber = DepoContraRecv
            End If

            If intSqlCode = 0 Then Exit Function
            Dim recvCode As Integer = intSqlCode
            pRecvCode = recvCode
            pPaymentType = Strings.Left(cls00Regional.String_Filter(pPaymentType), 20)
            pBankID = "CONTRA"
            pChequeRef = Strings.Left(cls00Regional.String_Filter(pChequeRef), 20)
            Dim custName = cls00Regional.String_Filter(pCustName)
            Dim custCode = cls00Regional.String_Filter(pCustCode)
            Dim calendarPeriod As String = ""
            Dim glPeriod As String = ""
            Dim docuCode As Decimal = Val(cls00Common.pGetFiledValue("m02SO", "Code", "SoNumber", pSONumber, vpConnStr))
            If vppPeriodCurrent = "" Then
                calendarPeriod = cls00Regional.Period_Calendar(pReceiptDate)
            Else
                calendarPeriod = vppPeriodCurrent
            End If
            If calendarPeriod <> "" Then glPeriod = cls00Regional.Period_Accounting(calendarPeriod)

            If recvVoucherNumber = "" Then
                If cls02bank.m02Bank_WithCalPeriod("RECV", "") = True Then
                    recvVoucherNumber = cls00DocControl.DocControl_Add(cls02bank.Bank_Prefix("RECV", pBankID), vppDocWidthRecv, calendarPeriod)
                Else
                    recvVoucherNumber = cls00DocControl.DocControl_Add2(cls02bank.Bank_Prefix("RECV", pBankID), vppDocWidthRecv)
                End If
                recvVoucherNumber = cls00Regional.String_Filter(recvVoucherNumber)
            End If

            If DepoContraRecv = "" Then
                cls00Connection.UpdateData("Update m02so set DepoContraRecvNo = '" & recvVoucherNumber & "' where sonumber='" & pSONumber & "' ")
            End If
            cls00Connection.UpdateData("update m02Recv set  PostStatus='O',GlStatus='O',BankStatus='O',FS='O',VoucherNumber=N'" & recvVoucherNumber & "', 
                                        DocuType = 'EATS-CR', DocuID = '" & cls00Regional.String_Filter(pSONumber) & "', DocuCode = " & docuCode & ",
                                        Comments = '" & Commments & "' ,  CalendarPeriod=N'" & calendarPeriod & "',GlPeriod='" & glPeriod & "',
                                        ChequeCurrency ='" & cls00Common.pGetFiledValue("m02Bank", "Currency", "BankID", pBankID, vpConnStr) & "',ExchangeRate=1,BankExchangeRate=1,
                                        BaseAmount = " & pChequeAmt & ", AppliedBase = " & pChequeAmt & ", OrderNo = '" & pSONumber & "',
                                        ReceiptDate = " & cls00Regional.String_SQLDate(pReceiptDate) & ", ChequeDate = " & cls00Regional.String_SQLDate(pReceiptDate) & ",
                                        PaymentType = N'" & pPaymentType & "',BankId=N'" & pBankID & "',Cheque=N'" & pChequeRef & "',ChequeAmount=" & pChequeAmt & ",
            BankAmount =" & pChequeAmt & ",ContactTypeAcc=N'" & pContactType & "',ContactType=N'" & pContactType & "',CustomerCodeAcc=N'" & custCode & "',
                                        CustomerCode=N'" & custCode & "',ReceiptFromAcc=N'" & custName & "',ReceiptFrom=N'" & custName & "'      
                                        where code=" & intSqlCode)

            pChequeAmt = 0

            Dim strSubCode As String = "", strRefType As String = "", strGst As String = "", strSubLedgerCode As String = "", strLedgerCode As String = "", strLedgerName As String = "",
                    strCurrency As String = "", strSequence As String = "", strSqlInsert As String = ""
            Dim dblGstRate As Decimal = 0, dblCostValue As Decimal = 0, dblAvgCost As Decimal = 0,
                dblUnitOriginal As Decimal = 0, dblValueOriginal As Decimal = 0, dblGSTOriginal As Decimal = 0,
                dblAppliedOriginal As Decimal = 0, dblUnitBase As Decimal = 0, dblValueBase As Decimal = 0, dblTaxBase As Decimal = 0,
                dblGSTBase As Decimal = 0

            For k = 0 To RowCount(dsDepo) - 1
                pChequeAmt = pChequeAmt
                strSequence = Global.Z02Sales.m02Sales.m02Sales_GetNextSequence(recvVoucherNumber)
                strSubCode = "DEPO"
                strRefType = GetDsValue(dsDepo, "depositno", k)
                strGst = GetDsValue(dsDepo, "GST", k)
                strLedgerCode = GetDsValue(dsDepo, "Ledger", k)
                strSubLedgerCode = GetDsValue(dsDepo, "SubLedger", k)
                strLedgerName = cls02COA.COA_LedgerName(strLedgerCode, strSubLedgerCode)
                dblGstRate = Format2Value(GetDsValue(dsDepo, "GstRate", k))
                dblUnitOriginal = Format2Value(GetDsValue(dsDepo, "DepoAmt", k))
                dblUnitBase = dblUnitOriginal
                dblValueOriginal = dblUnitOriginal
                dblValueBase = dblUnitOriginal
                dblAppliedOriginal = dblUnitOriginal
                dblGSTOriginal = 0
                dblGSTBase = 0
                pChequeAmt = pChequeAmt + dblUnitOriginal

                strSqlInsert = "INSERT INTO m02RecvDet (
                                SubCode, Quantity,  VoucherNumber, RefType, Currency, ExchangeRate, 
                                Description, 
                                UnitBase, UnitOriginal, ValueOriginal, ValueBase,
                                Gst, GstRate, 
                                LedgerCode, SubLedgerCode, LedgerName ,Sequence,
                                ContactType , CustCode, CustName ) 
                                VALUES (
                                'DEPO' , 1 , N'" & recvVoucherNumber & "', N'" & strRefType & "' , N'" & strCurrency & "' , " & dblExchangeRate & " ,
                                'CONTRA For [" & strRefType & "]' ," & dblUnitBase & "," & dblUnitOriginal & "," & dblValueOriginal & "," & dblValueBase & ",
                                N'" & strGst & "'," & dblGSTBase & "," & "N'" & strLedgerCode & "' ,N'" & strSubLedgerCode & "',N'" & strLedgerName & "',N'" & strSequence & "',
                                 N'" & pContactType & "',N'" & custCode & "', N'" & custName & "' )"


                If cls00Connection.UpdateData(strSqlInsert, vpConnStr) = False Then
                    MsgBox("Error Inserting Record. Please Check Connection")
                End If
            Next


            pChequeAmt = pChequeAmt * -1

            ''ARIN 
            Dim desc As String = Strings.Left(cls00Regional.String_Filter(pChequeRef & " For Inv: " & pVoucherNumber), 500)

            intSqlCode = cls02Recv.InitSqlCode("m02RecvDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCode = 0 Then Exit Function

            Dim LedgerName As String = cls02COA.COA_LedgerName(cls00Common.pGetLedgerCodeFromSeparator(vppLedgerAr), cls00Common.pGetSubLedgerCodeFromSeparator(vppLedgerAr))
            cls00Connection.UpdateData("update m02RecvDet set VoucherNumber=N'" & recvVoucherNumber & "',   SubCode='ARIN',GST='NA',GstRate=0,Quantity=1,ExchangeRate=1,ExchangePL=0,
                                                              GstOriginal=0,Gstbase=0,  BalanceOriginal=0,BalanceBase=0,Description =N'" & desc & "',RefType=N'" & pVoucherNumber & "',
                                                              TaxBase=" & pChequeAmt & ",UnitOriginal=" & pChequeAmt & ",UnitBase=" & pChequeAmt _
                                       & ",ValueOriginal=" & pChequeAmt & ",ValueBase=" & pChequeAmt & ",AppliedOriginal=" & pChequeAmt & ",AppliedBase=" & pChequeAmt _
                                       & ",LedgerCode=N'" & Strings.Left(cls00Regional.String_Filter(cls00Common.pGetLedgerCodeFromSeparator(vppLedgerAr)), 10) _
                                       & "', SubLedgerCode = N'" & Strings.Left(cls00Common.pGetSubLedgerCodeFromSeparator(vppLedgerAr), 10) & "' " _
                                       & ", LedgerName =N'" & LedgerName & "' where code=" & intSqlCode)



            If cls00Regional.Period_RVLOCK(calendarPeriod) = "Y" Then
                If pPrompt Then
                    MsgBox(calendarPeriod & " is lock")
                End If
                Exit Function
            End If

            cls00Common.pProcessNullFields("m02RecvDet", vpConnStr, " VoucherNumber = '" & recvVoucherNumber & "' ")
            cls00Common.pProcessNullFields("m02Recv", vpConnStr, " VoucherNumber = '" & recvVoucherNumber & "' ")

            Call cls02GL.UpdateHeader(recvVoucherNumber, "RECV")
            Call cls02Recv.UpdateHeaderValues(recvVoucherNumber) '[CHENGWENKAI]ST201306-23 1530 06062013
            Call Global.Z02Recv.pRecalculateF3ChequeAmtIs0BaseOnF4(recvVoucherNumber)



            m33OrderConfirmation_Recv_Depo = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub M02SALES_UPDATE(ByVal PCODE As String, Optional ByVal pConnstr As String = "", Optional ByVal pPromt As Boolean = True)
        Try
            If pConnstr.Trim = "" Then pConnstr = vpConnStr
            Dim DsTemp As New DataSet
            DsTemp = cls00Connection.getDataSet(" SELECT Code, PostStatus, GlStatus, UE, GE, VoucherNumber, DocType,Location, SalesDate, " &
            "StaffCode, CustName, ReferenceYour, Currency, ValueOriginal+GstOriginal AS AppliedOriginal1, " &
            "ValueOriginal+GstOriginal-CreditOriginal-ReceiptOriginal AS BalanceOriginal1, " &
            "DueDate, DateDiff(""d"", GetDate(), DueDate) AS Age, ReceiptOriginal, * " &
            "FROM m02Sales WHERE 1 = 1 " & " AND code=" & PCODE, pConnstr)

            If RowCount(DsTemp) <= 0 Then Exit Sub

            Dim strVoucherNumber As String, strErrorCode As String = ""

            strVoucherNumber = GetDsValue(DsTemp, "VoucherNumber")

            If cls00Regional.Period_ARLock(GetDsValue(DsTemp, "CalendarPeriod")) = "Y" Then
                If pPromt Then MsgBox("This Calendar Period is LOCKED for AMEND!", vbCritical)
                GoTo ExitFunction 'Exit Sub
            End If

            If cls02GL.UpdateCheck(strVoucherNumber, "ARIN", strErrorCode) = False Then
                If pPromt Then MsgBox("You CANNOT UPDATE this one!" & vbCrLf &
                    cls02GL.UpdateCheckError(strErrorCode), vbCritical)
                GoTo ExitFunction 'Exit Sub
            End If

            If GetDsValue(DsTemp, "PostStatus") <> "O" Then Exit Sub

            If vpSec0207Update_CN = False And GetDsValue(DsTemp, "DocType") = "ARCN" Then
                If pPromt Then MsgBox("Type 'ARCN' Update Not Allowed !", vbCritical)
                GoTo ExitFunction 'Exit Sub
            End If

            ' Sales Journal
            If GetDsValue(DsTemp, "DocType") = "ARSJ" And Val(GetDsValue(DsTemp, "ValueBase")) + Val(GetDsValue(DsTemp, "GstBase")) <> 0 Then
                If pPromt Then MsgBox("The total value is not ZERO!", vbCritical)
                GoTo ExitFunction ' Exit Sub
            End If

            ' Not allowed to update if Voucher Number like 'SY*' and 'SYS*'
            If strVoucherNumber Like "SY*" Then
                If pPromt Then MsgBox("You can not UPDATE a TEMP Invoice!", vbCritical)
                GoTo ExitFunction ' Exit Sub
            End If

            If cls02Sales.m02Sales_Update_CheckError(strVoucherNumber) = True Then
                If pPromt Then MsgBox("There are Checking Error found in Details!! " & Chr(13) & Chr(13) _
                 & "Please check Details again before [UPDATE]", vbInformation)
                Exit Sub
            End If

            If cls02Accounts.PCheckSource(DsTemp, True) = False Then Exit Sub

            cls00Connection.UpdateData("UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', PostStatus='P', LastAddEditStaff='" & vpStaffId & "', LastAddEdit = getDate() WHERE Code = " & PCODE & "  ", vpConnStr)


            Dim dsProspect As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber = N'" & strVoucherNumber & "' ", vpConnStr)
            If vpMod0601 = True Then Call cls06Prospect.Update_Prospect(dsProspect, "U")


            Dim dsJobOrder As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber = N'" & strVoucherNumber & "' ", vpConnStr)
            If vpMod1001 = True And vpMod1201 = False Then Call cls10FileTrack.Update_m10JobOrder(dsJobOrder, "U")


            Dim dsDist As New DataSet
            dsDist = pRecDist(DsTemp)
            Dim WareHouseLocation As String = ""
            With dsDist
                Dim dblAmount As Double, dblGstAmount As Double, boolVeis As Boolean

                boolVeis = False
                dblAmount = 0
                dblGstAmount = 0

                'Display the information

                Dim f00Prompt As New f00Prompt
                If pPromt Then
                    With f00Prompt
                        .btnYes.Visible = False
                        .btnNo.Visible = False
                        .Text = "Updating"
                        .Show()
                        .Enabled = False
                    End With
                End If


                Dim i As Integer
                For i = 0 To RowCount(dsDist) - 1
                    If pPromt Then
                        f00Prompt.lblDesc.Text = strVoucherNumber & vbCrLf & vbCrLf & GetDsValue(dsDist, "RefType", i)
                        f00Prompt.lblDesc.Refresh()
                    End If

                    If .Tables(0).Rows(i)!SubCode.ToString = "STCK" Then
                        Dim strSqlUpdate As String = "UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', "

                        If .Tables(0).Rows(i)!ManualSlsCost.ToString <> "Y" Then
                            strSqlUpdate = strSqlUpdate &
                                " AvgCost = " & Val(cls14Stock.m14Stock_AvgCost(.Tables(0).Rows(i)!RefType.ToString)) & ", " &
                                " CostValue=" & Val(cls14Stock.m14Stock_AvgCost(.Tables(0).Rows(i)!RefType.ToString)) & " * " & Val(.Tables(0).Rows(i)!Quantity.ToString) & ", " &
                                " EstUnitCost=" & Val(cls14Stock.m14Stock_POSCost(.Tables(0).Rows(i)!RefType.ToString)) & ", " &
                                " EstCostValue= " & Val(cls14Stock.m14Stock_POSCost(.Tables(0).Rows(i)!RefType.ToString)) & " * " & Val(.Tables(0).Rows(i)!Quantity.ToString) & " " &
                                " WHERE Code = " & .Tables(0).Rows(i)!code.ToString & " "
                        Else
                            strSqlUpdate = strSqlUpdate &
                                " CostValue=" & Val(.Tables(0).Rows(i)!AvgCost.ToString) & " * " & Val(.Tables(0).Rows(i)!Quantity.ToString) & ", " &
                                " EstUnitCost=" & Val(cls14Stock.m14Stock_POSCost(.Tables(0).Rows(i)!RefType.ToString)) & ", " &
                                " EstCostValue= " & Val(cls14Stock.m14Stock_POSCost(.Tables(0).Rows(i)!RefType.ToString)) & " * " & Val(.Tables(0).Rows(i)!Quantity.ToString) & " " &
                                " WHERE Code = " & .Tables(0).Rows(i)!code.ToString & " "
                        End If

                        If cls00Connection.UpdateData(strSqlUpdate, vpConnStr) = False Then
                            Throw New Exception("Fail Updating Sales Details Record")
                        End If
                        WareHouseLocation = .Tables(0).Rows(i)!CostCode.ToString
                    End If

                    Call cls02Sales.Update_ARIN(DsTemp, dsDist, "U", i)

                    'Specialy for VEIS
                    If .Tables(0).Rows(i)!SubCode.ToString = "VEIS" Then
                        boolVeis = True
                    Else
                        dblAmount = dblAmount + Val(.Tables(0).Rows(i)!ValueBase.ToString)
                        dblGstAmount = dblGstAmount + Val(.Tables(0).Rows(i)!GSTBase.ToString)
                    End If
                Next i

                If pPromt Then
                    f00Prompt.Close()
                    f00Prompt.Dispose()
                End If

                If vpMod2101 = True Then Call cls21Hire.m21BillSchedule_Sales_RentalContract_UpdateReverse(DsTemp, "U", pPromt)

                'If dblAmount + dblGstAmount > 0 And boolVeis Then

                'End If
            End With

            cls00Connection.UpdateData("UPDATE m02Sales SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', Location=N'" & cls00Regional.String_Filter(WareHouseLocation) & "' WHERE Code = " & PCODE & "  ")

            Call cls02Sales.Sales_Header_Insert_Commission(strVoucherNumber)

            Call cls02Sales.Sales_RecalculateHeader_Recv_Jrnv(strVoucherNumber)
            Call cls02Sales.Sales_RecalculateHeader_Recv_Jrnv_ExGl(strVoucherNumber)
            Call cls02Sales.Sales_RecalculateHeader_Commission(strVoucherNumber)

            If vppSysEventLog = "Y" Then
                Call cls07Maintain.EventLog_Insert(vpStaffId, "SLSINV", GetDsValue(DsTemp, "VoucherNumber"), "UPDATE", Now, Val(GetDsValue(DsTemp, "AppliedBase")), Val(GetDsValue(DsTemp, "ValueBase")), Val(GetDsValue(DsTemp, "GSTBase")), GetDsValue(DsTemp, "CustCode"), "", PCODE)
            End If

            dsDist.Clear()
            dsDist.Dispose()
            DsTemp.Clear()
            DsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
ExitFunction:
    End Sub

    Public Function pRecDist(ByVal pDsTemp As DataSet) As DataSet ' To retrieve data from database to display in environment screen
        pRecDist = Nothing
        Dim strSqlDist As String
        Dim ds02SalesDist As New DataSet
        Try
            If GetDsValue(pDsTemp, "PostStatus") = "O" Or GetDsValue(pDsTemp, "PostStatus") = "V" Then
                ' Delete Details where SUB CODE or LEDGER CODE is empty
                strSqlDist = "DELETE FROM m02SalesDet WHERE VoucherNumber = N'" & GetDsValue(pDsTemp, "VoucherNumber") & "' AND " _
                & "(SubCode IS NULL OR SubCode = '') AND (LedgerCode IS NULL OR LedgerCode = '' " _
                & "AND ValueOriginal = 0) "

                If cls00Connection.UpdateData(strSqlDist, vpConnStr) = False Then MsgBox("Fail Deleting  ")
            End If
            strSqlDist = "SELECT * FROM m02SalesDet " &
                         "WHERE VoucherNumber = N'" & GetDsValue(pDsTemp, "VoucherNumber") & "' " &
                         "ORDER BY Sequence, Code "
            ds02SalesDist = cls00Connection.getDataSet(strSqlDist, vpConnStr)
            pRecDist = ds02SalesDist
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub pDuplicateSOHeader(pCode As String, SoNumber As String)
        Try
            Dim SqlDuplicate As String
            SqlDuplicate = " Insert Into m02So ( [SoNumber],[SystemPrefix],[DocType],[DocPrefix],[SoDate],[CalendarPeriod],[GlPeriod],[PostStatus],[GlStatus], " &
                " [BillStatus],[DeliverStatus],[ReferenceOur],[ReferenceYour],[Terms],[TermsDay],[ContactType],[CustCode],[CustBranchCode], " &
                " [CustContactCode],[CustAttention],[CustName],[CustAddBlock],[CustAddNos],[CustAddFloor],[CustAddUnit],[CustAddBuilding], " &
                " [CustAddStreet],[CustAddPostal],[CustAddCity],[CustAddState],[CustAddCountry],[CustTelephone],[DeliveryAddress1],[DeliveryAddress2], " &
                " [RequireDate],[DueDate],[Currency],[ValueOriginal],[BillOriginal],[BalanceOriginal],[NumberItem],[TotalQuantity],[SequenceMax], " &
                " [SequenceJump],[Comments],[PrepareByCode],[SupportCode],[InChargeCode],[LastAddEdit],[CustFax],[CustAddress1],[AutoSoYN], " &
                " [CloseDate],[CloseStatus],[PROJECTCODE],[ProspectID],[ConfirmDate],[AprovSt],[AprovStaff],[AprovNotes],[AprovDate],[Gst], " &
                " [ExpFactor],[ValidityDays],[ExpiryDt],[IncoTerm],[DeliveryComments],[EntryStaff],[EntryDate],[LastAddEditStaff],[LastAddEditDate], " &
                " [CSt],[KSt],[PSt],[DSt],[PONo],[EventDate],[EventTime],[DeliveryDate],[DeliveryTime],[MenuID],[MenuGroupID],[NoPax],[AgreedPrice], " &
                " [InlGST],[CustDelAddBlock],[CustDelAddNos],[CustDelAddFloor],[CustDelAddUnit],[CustDelAddress1],[CustDelAddBuilding], " &
                " [CustDelAddStreet],[CustDelAddPostal],[CustDelAddCity],[CustDelAddState],[CustDelAddCountry],[CustDelTelephone],[CustDelFax], " &
                " [CustMobile],[CustDelMobile],[CustEmail],[CustDelEmail],[CustDelAtt],[NoLift],[NoParking],[DelDate],[DelTime],[DelBy],[VehicleNo], " &
                " [CollectionDate],[CollectionTime],[SchDelTime],[SchDelDate],[PayType],[MealType],[SchCollectionDate],[SchCollectionTime], " &
                " [CollectionVehicleNo],[ASt],[UploadDate],[LiftLanding],[JobOrder],[SourceSQLID],[ColDate],[ColTime],[MainSoNo],[DelYN],[ColYN] )  " &
                "       (Select N'" & SoNumber & "',[SystemPrefix],[DocType],[DocPrefix],[SoDate],[CalendarPeriod],[GlPeriod],[PostStatus],[GlStatus], " &
                " [BillStatus],[DeliverStatus],[ReferenceOur],[ReferenceYour],[Terms],[TermsDay],[ContactType],[CustCode],[CustBranchCode], " &
                " [CustContactCode],[CustAttention],[CustName],[CustAddBlock],[CustAddNos],[CustAddFloor],[CustAddUnit],[CustAddBuilding], " &
                " [CustAddStreet],[CustAddPostal],[CustAddCity],[CustAddState],[CustAddCountry],[CustTelephone],[DeliveryAddress1],[DeliveryAddress2], " &
                " [RequireDate],[DueDate],[Currency],[ValueOriginal],[BillOriginal],[BalanceOriginal],[NumberItem],[TotalQuantity],[SequenceMax], " &
                " [SequenceJump],[Comments],[PrepareByCode],[SupportCode],[InChargeCode],[LastAddEdit],[CustFax],[CustAddress1],[AutoSoYN], " &
                " [CloseDate],[CloseStatus],[PROJECTCODE],[ProspectID],[ConfirmDate],[AprovSt],[AprovStaff],[AprovNotes],[AprovDate],[Gst], " &
                " [ExpFactor],[ValidityDays],[ExpiryDt],[IncoTerm],[DeliveryComments],[EntryStaff],[EntryDate],[LastAddEditStaff],[LastAddEditDate], " &
                " [CSt],[KSt],[PSt],[DSt],[PONo],[EventDate],[EventTime],[DeliveryDate],[DeliveryTime],[MenuID],[MenuGroupID],[NoPax],[AgreedPrice], " &
                " [InlGST],[CustDelAddBlock],[CustDelAddNos],[CustDelAddFloor],[CustDelAddUnit],[CustDelAddress1],[CustDelAddBuilding], " &
                " [CustDelAddStreet],[CustDelAddPostal],[CustDelAddCity],[CustDelAddState],[CustDelAddCountry],[CustDelTelephone],[CustDelFax], " &
                " [CustMobile],[CustDelMobile],[CustEmail],[CustDelEmail],[CustDelAtt],[NoLift],[NoParking],[DelDate],[DelTime],[DelBy],[VehicleNo], " &
                " [CollectionDate],[CollectionTime],[SchDelTime],[SchDelDate],[PayType],[MealType],[SchCollectionDate],[SchCollectionTime], " &
                " [CollectionVehicleNo],[ASt],[UploadDate],[LiftLanding],[JobOrder],[SourceSQLID],[ColDate],[ColTime],[MainSoNo],[DelYN],[ColYN] " &
                " from m02So where Code = " & pCode & "  )"

            cls00Connection.UpdateData(SqlDuplicate)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pDuplicateSODet(SoNumber As String, NewSoNumber As String)
        Try
            Dim SqlDuplicate As String
            SqlDuplicate = " Insert Into m02SoDet ( [SoNumber],[SubCode],[MainRefCode],[RefType],[BillStatus],[DeliverStatus],[CostCode],[ItemCode],[DetailCode], " &
                " [Sequence],[Description],[Comments],[Currency],[QuantityOrder],[QuantityIn],[QuantityBill],[UnitMs],[UnitOriginal],[ValueOriginal], " &
                " [AppliedBill],[LedgerCode],[LedgerName],[SubType],[DiscP],[MatrixCode],[Level],[Col1],[Col2],[Col3],[Col4],[Col5],[Col6],[EntryStaff], " &
                " [EntryDate],[LastAddEditStaff],[LastAddEditDate],[KSt],[MenuGroupID],[MenuGroupName],[MenuItemID],[MenuItemDesc],[FoodItemDesc], " &
                " [SubLedgerCode],[SourceSQLID],[POSQLCode],[PONumber],[MenuOrderID],[EventDescrip1],[NoDel],[EventDate],[EventTime]) " &
                " (Select Top 1 N'" & NewSoNumber & "',[SubCode],[MainRefCode],[RefType],[BillStatus],[DeliverStatus],[CostCode],[ItemCode],[DetailCode]," &
                " [Sequence],[Description],[Comments],[Currency],[QuantityOrder],[QuantityIn],[QuantityBill],[UnitMs],0,0, " &
                " [AppliedBill],[LedgerCode],[LedgerName],[SubType],[DiscP],[MatrixCode],[Level],[Col1],[Col2],[Col3],[Col4],[Col5],[Col6],[EntryStaff], " &
                " [EntryDate],[LastAddEditStaff],[LastAddEditDate],[KSt],[MenuGroupID],[MenuGroupName],[MenuItemID],[MenuItemDesc],[FoodItemDesc], " &
                " [SubLedgerCode],[SourceSQLID],[POSQLCode],[PONumber],[MenuOrderID],[EventDescrip1],[NoDel],[EventDate],[EventTime] " &
                " from m02SoDet where SoNumber = '" & SoNumber & "'  and NoDel = 0)"
            cls00Connection.UpdateData(SqlDuplicate)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pConvertSODet(SoNumber As String, NewSoNumber As String, NoDel As Decimal)
        Try
            Dim SqlConvertSODet As String
            SqlConvertSODet = "update m02SOdet set SoNumber = N'" & NewSoNumber & "' where SoNumber = N'" & SoNumber & "' and NoDel = " & NoDel
            cls00Connection.UpdateData(SqlConvertSODet)

            pUpdateEventDateSO(NewSoNumber, NoDel)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pDupRecalulate(SONumber As String, vDs33OrderConfirmation As DataSet)
        Try
            Dim vNumberItem As Integer, vDistValueOriginal As Double
            Dim vTotalQuantity As Double
            vDistValueOriginal = 0
            vNumberItem = 0
            vTotalQuantity = 0

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT * FROM m02SODet WHERE SONumber=N'" & SONumber & "' ")
            For a = 0 To RowCount(dsTemp) - 1
                vNumberItem = vNumberItem + 1
                vTotalQuantity = vTotalQuantity + Val(GetDsValue(dsTemp, "QuantityOrder", a))
                vDistValueOriginal = vDistValueOriginal + Val(GetDsValue(dsTemp, "ValueOriginal", a))
            Next a
            cls00Connection.UpdateData("UPDATE m02SO SET NumberItem=" & vNumberItem & ",TotalQuantity=" & vTotalQuantity & ",ValueOriginal=" & vDistValueOriginal &
                                       ", BalanceOriginal=" & Val(vDistValueOriginal) - Val(GetDsValue(vDs33OrderConfirmation, "BillOriginal")) & " WHERE SONumber=N'" & SONumber & "'")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function m33Recipe_RecipeCost(pStockID As String) As Decimal
        m33Recipe_RecipeCost = 0
        If pStockID = "" Then Exit Function
        Using ds = cls00Connection.getDataSet("Select * from m14Kit where KitID='" & pStockID & "' And Status='C'")
            If RowCount(ds) > 0 Then
                If vppOrderConfirmationCostUse = "ESTCOST" Then
                    m33Recipe_RecipeCost = Format2Value(GetDsValue(ds, "posCost"))
                Else
                    m33Recipe_RecipeCost = Format2Value(GetDsValue(ds, "AdjustedTotalCost"))
                End If
            End If
        End Using
    End Function

    Public Function m33OrderConfirmation_PostKitchen(ByVal pSoNumber As String, Optional ByVal pPrompt As Boolean = True, Optional pAssignedKitchen As String = "") As Boolean
        m33OrderConfirmation_PostKitchen = False
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("select * from m02SO where SoNumber=N'" & cls00Regional.String_Filter(pSoNumber) & "'")
            If RowCount(ds) <= 0 Then Exit Function
            If pPrompt Then
                If MsgBox("Are you sure that you want to " & Chr(13) & Chr(13) &
                          "[POST TO KITCHEN] for Order No " & pSoNumber & "?",
                          vbYesNo + vbDefaultButton1) = vbNo Then Exit Function
            End If
            Dim dsDet As New DataSet, detSql = ""
            detSql = "SELECT distinct D.FoodItems,A.*,B.Kitchen,B.PrepareQty,B.PrepareUnitMs,B.CSt,B.PSt,B.SchCookDate,B.SchCookTime,B.SchPackDate,B.SchPackTime 
                        FROM VW_m02SoDet A left join m33KitchenTransaction B on B.DocuSQLCode=A.code 
                        inner join m14Stock C on A.RefType=C.StockID 
                        inner join m14Stock_Ext01 D on C.StockID=D.StockID 
                        WHERE  A.SONumber = N'" & cls00Regional.String_Filter(pSoNumber) & "' order by A.Sequence"
            If vppShowKitchenSectionAccordingToRecipe = True Then
                detSql = "SELECT distinct D.FoodItems,A.*, itemSection.Section,B.Kitchen,B.PrepareQty,B.PrepareUnitMs,B.CSt,B.PSt,B.SchCookDate,B.SchCookTime
                            ,B.SchPackDate,B.SchPackTime 
                            FROM VW_m02SoDet A left join m33itemSection itemSection on itemSection.itemId = A.RefType 
                            left join m33KitchenTransaction B on B.DocuSQLCode=A.code 
                            inner join m14Stock C on A.RefType=C.StockID 
                            inner join m14Stock_Ext01 D on C.StockID=D.StockID 
                            WHERE A.SONumber = N'" & cls00Regional.String_Filter(pSoNumber) & "' order by A.Sequence"
            End If
            dsDet = cls00Connection.getDataSet(detSql)
            If RowCount(dsDet) <= 0 Then Exit Function
            cls00Connection.UpdateData("delete from m33KitchenTransaction where CSt='O' and DocuRefNo='" & pSoNumber & "'")

            Dim actionID As String = cls00DocControl.DocControl_Add("KT", 6, cls00Regional.Period_SetNow())
            Dim eventDateTime, eventDate, eventTime, collectionDate As String
            eventDateTime = ""
            eventDate = ""
            eventTime = ""
            If IsDate(GetDsValue(ds, "SchCookDate")) AndAlso cls00Regional.CheckTimeFormat(GetDsValue(ds, "SchCookTime")) Then
                eventDate = CDate(GetDsValue(ds, "SchCookDate")).ToString("dd/MM/yyyy")
                eventDateTime = CDate(GetDsValue(ds, "SchCookDate")).ToString("dd/MM/yyyy") & " " & GetDsValue(ds, "SchCookTime")
                eventTime = CDate(eventDateTime).ToString("HH:mm")
            Else
                If IsDate(GetDsValue(ds, "EventDate")) Then
                    eventDate = CDate(GetDsValue(ds, "EventDate")).ToString("dd/MM/yyyy")
                    If GetDsValue(ds, "EventTime") <> "" Then
                        If cls00Regional.CheckTimeFormat(GetDsValue(ds, "EventTime")) = True Then
                            eventDateTime = CDate(GetDsValue(ds, "EventDate")).ToString("dd/MM/yyyy") & " " & GetDsValue(ds, "EventTime")
                            eventTime = CDate(eventDateTime).ToString("HH:mm")
                        End If
                    End If
                End If
                If IsDate(eventDateTime) Then
                    Using dsMenu = cls00Connection.getDataSet("select * from m33Menu where MenuGroupID=N'" & cls00Regional.String_Filter(GetDsValue(ds, "MenuGroupID")) & "' and MenuID=N'" & cls00Regional.String_Filter(GetDsValue(ds, "MenuID")) & "'")
                        If RowCount(dsMenu) > 0 Then
                            Dim cookTime As Integer = Val(GetDsValue(dsMenu, "CookLeadTime"))
                            eventDate = CDate(eventDateTime).AddMinutes(-cookTime).ToString("dd/MM/yyyy")
                            eventTime = CDate(eventDateTime).AddMinutes(-cookTime).ToString("HH:mm")
                        End If
                    End Using
                End If
            End If

            collectionDate = ""
            If IsDate(GetDsValue(ds, "CollectionDate")) Then collectionDate = CDate(GetDsValue(ds, "CollectionDate")).ToString("dd/MM/yyyy")


            For i = 0 To RowCount(dsDet) - 1
                Dim FoodItems = True
                If GetDsValue(dsDet, "FoodItems", i) = "" Then
                    FoodItems = False
                Else
                    FoodItems = GetDsValue(dsDet, "FoodItems", i)
                End If
                If GetDsValue(dsDet, "SubCode", i) <> "EATS" Or Not FoodItems Then Continue For

                Dim strSql As String = "Insert Into m33KitchenTransaction (ST, CSt, PSt, DSt, DocuType, DocuRefNo , DocuSQLCode, MenuID , MenuGroupID, MenuItem , 
                                MenuItemID, Kitchen , Section, Chef , OrderPax, PrepareQty , PrepareUnitMs, actionID , ItemID, ItemName , SchCookDate, SchCookTime , 
                                CollectionDate, CollectionTime , EntryStaff, EntryDate , LastAddEditStaff, LastAddEditDate)
                                Values
                                ('O', 'O', 'O', 'O', 'SOOD', @DocuRefNo, @DocuSQLCode, @MenuID, @MenuGroupID, @MenuItem, 
                                @MenuItemID, @Kitchen, @Section, @Chef, @OrderPax, @PrepareQty, @PrepareUnitMs, @ActionID, @ItemID, @ItemName, @SchCookDate, @SchCookTime, 
                                @CollectionDate, @CollectionTime, @txtEntryStaff, GETDATE(), @txtLastAddEditStaff, GETDATE())"

                'Establish Connection
                Dim conn As New SqlConnection(vpConnStr)
                conn.Open()

                Dim dsFieldLength As New DataSet
                dsFieldLength = pGetTableFields("m33KitchenTransaction", vpConnStr)

                ' Create SQL Command
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                Dim kitchen As String = "", section As String = "", chef As String = ""
                If vpMod3347 Then
                    If vppSchedulerAssignKitchenUseCompanyGroup Then
                        Using dsCompGrp = cls00Connection.getDataSet("Select B.* from m02so A inner join m01CompanyGroup B On A.CompanyGroup=B.CompanyGroup where A.SONumber='" & pSoNumber & "'")
                            If RowCount(dsCompGrp) > 0 Then
                                kitchen = GetDsValue(dsCompGrp, "Location")
                            End If
                        End Using
                    Else
                        kitchen = cls00Regional.String_Filter(pAssignedKitchen)
                    End If
                Else
                    If GetDsValue(dsDet, "MenuItemID", i) <> "" And GetDsValue(dsDet, "MainRefCode", i) <> "" And GetDsValue(dsDet, "MenuGroupID", i) <> "" Then
                        Dim dsMenuItem As New DataSet
                        dsMenuItem = cls00Connection.getDataSet("select * from m33MenuItem where MenuItem=N'" & cls00Regional.String_Filter(GetDsValue(dsDet, "MenuItemID", i)) & "' and MenuID=N'" & cls00Regional.String_Filter(GetDsValue(dsDet, "MainRefCode", i)) & "' and MenuGroupID=N'" & cls00Regional.String_Filter(GetDsValue(dsDet, "MenuGroupID", i)) & "'")
                        If RowCount(dsMenuItem) > 0 Then
                            kitchen = GetDsValue(dsMenuItem, "Kitchen")
                            section = GetDsValue(dsMenuItem, "section")
                            chef = GetDsValue(dsMenuItem, "chief")
                        End If
                        dsMenuItem.Clear()
                        dsMenuItem.Dispose()
                    End If
                End If
                If vppShowKitchenSectionAccordingToRecipe = True Then
                    section = GetDsValue(dsDet, "section", i)
                End If
                ' Add Command Parameters 
                cmdSql.Parameters.Add(New SqlParameter("@DocuRefNo", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsDet, "SoNumber", i), pGetFieldLength(dsFieldLength, "DocuRefNo"))
                cmdSql.Parameters.Add(New SqlParameter("@DocuSQLCode", SqlDbType.NVarChar)).Value = Strings.Left(Val(GetDsValue(dsDet, "Code", i)), pGetFieldLength(dsFieldLength, "DocuSQLCode"))
                cmdSql.Parameters.Add(New SqlParameter("@MenuID", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsDet, "MainRefCode", i), pGetFieldLength(dsFieldLength, "MenuID"))
                cmdSql.Parameters.Add(New SqlParameter("@MenuGroupID", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsDet, "MenuGroupID", i), pGetFieldLength(dsFieldLength, "MenuGroupID"))
                cmdSql.Parameters.Add(New SqlParameter("@MenuItem", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsDet, "MenuItemDesc", i), pGetFieldLength(dsFieldLength, "MenuItem"))
                cmdSql.Parameters.Add(New SqlParameter("@MenuItemID", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsDet, "MenuItemID", i), pGetFieldLength(dsFieldLength, "MenuItemID"))
                cmdSql.Parameters.Add(New SqlParameter("@Kitchen", SqlDbType.NVarChar)).Value = Strings.Left(kitchen, pGetFieldLength(dsFieldLength, "Kitchen"))
                cmdSql.Parameters.Add(New SqlParameter("@Section", SqlDbType.NVarChar)).Value = Strings.Left(section, pGetFieldLength(dsFieldLength, "Section"))

                cmdSql.Parameters.Add(New SqlParameter("@Chef", SqlDbType.NVarChar)).Value = Strings.Left(chef, pGetFieldLength(dsFieldLength, "Chef"))
                cmdSql.Parameters.Add(New SqlParameter("@OrderPax", SqlDbType.Int)).Value = Val(GetDsValue(dsDet, "col1", i))


                cmdSql.Parameters.Add(New SqlParameter("@PrepareQty", SqlDbType.Decimal)).Value = Val(GetDsValue(dsDet, "IngredientUseQty", i))
                cmdSql.Parameters.Add(New SqlParameter("@PrepareUnitMs", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsDet, "UnitMs", i), pGetFieldLength(dsFieldLength, "PrepareUnitMs"))

                cmdSql.Parameters.Add(New SqlParameter("@ActionID", SqlDbType.NVarChar)).Value = Strings.Left(actionID, pGetFieldLength(dsFieldLength, "ActionID"))
                cmdSql.Parameters.Add(New SqlParameter("@ItemID", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsDet, "RefType", i), pGetFieldLength(dsFieldLength, "ItemID"))
                cmdSql.Parameters.Add(New SqlParameter("@ItemName", SqlDbType.NVarChar)).Value = Strings.Left(GetDsValue(dsDet, "FoodItemDesc", i), pGetFieldLength(dsFieldLength, "ItemName"))

                cmdSql.Parameters.Add(New SqlParameter("@SchCookDate", SqlDbType.DateTime)).Value = IIf(eventDate = "", DBNull.Value, eventDate)
                cmdSql.Parameters.Add(New SqlParameter("@SchCookTime", SqlDbType.VarChar)).Value = Strings.Left(eventTime, pGetFieldLength(dsFieldLength, "SchCookTime"))
                cmdSql.Parameters.Add(New SqlParameter("@CollectionDate", SqlDbType.DateTime)).Value = IIf(collectionDate = "", DBNull.Value, collectionDate)
                cmdSql.Parameters.Add(New SqlParameter("@CollectionTime", SqlDbType.VarChar)).Value = Strings.Left(GetDsValue(ds, "CollectionTime"), pGetFieldLength(dsFieldLength, "CollectionTime"))

                cmdSql.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "EntryStaff"))
                cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "LastAddEditStaff"))

                cmdSql.ExecuteNonQuery()
                If (conn.State = ConnectionState.Open) Then
                    conn.Close()
                End If
                conn.Dispose()
                cmdSql.Dispose()

                cls00Connection.UpdateData("update m02SODet set KSt='P',LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "',LastAddEditDate=GETDATE() where code=" & GetDsValue(dsDet, "Code", i))
            Next

            Call cls00Common.pProcessNullFields("m33KitchenTransaction", vpConnStr, "DocuRefNo='" & pSoNumber & "'")
            SoUpdateToPackingDet(pSoNumber)

            dsDet.Dispose()
            ds.Dispose()
            Dim errorMsg = ""
            Using dsChk = cls00Connection.getDataSet(detSql)
                If RowCount(dsChk) > 0 Then
                    Dim allUnpostedDet = (From item As DataRow In dsChk.Tables(0)
                                          Where item.Item("Kst") = "O" Select item).ToList
                    If Not allUnpostedDet Is Nothing OrElse allUnpostedDet.Count = 0 Then
                        cls00Connection.UpdateData("update m02SO set KSt='P' where code=" & GetDsValue(ds, "Code"))
                    Else
                        errorMsg = "There are unposted detail(s) for Order " & pSoNumber & "."
                        Throw New Exception(errorMsg)
                    End If
                End If
            End Using
            If vppSysEventLog = "Y" Then
                Call cls07Maintain.EventLog_Insert(vpStaffId, "ORDER CONFIRMATION", pSoNumber, "POST KITCHEN", Now, 0, 0, 0, GetDsValue(ds, "CustCode"), GetDsValue(ds, "Code"))
            End If

            m33OrderConfirmation_PostKitchen = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m33OrderConfirmation_ExceedDiscountAmt(pOrderNo As String, pAmt As Decimal) As Boolean
        m33OrderConfirmation_ExceedDiscountAmt = False
        Using ds = cls00Connection.getDataSet("Select sum(isnull(ValueOriginal,0)) Total from m02SODet where SONumber='" & pOrderNo & "' And SubType like 'MENU%'")
            If RowCount(ds) > 0 Then
                Dim pct As Decimal = (pAmt / Format2Value(GetDsValue(ds, "Total"))) * 100
                Return m33OrderConfirmation_ExceedDiscountPct(pOrderNo, pct)
            End If
        End Using
    End Function
    Public Function m33OrderConfirmation_ExceedDiscountPct(pOrderNo As String, pDiscPct As Decimal) As Boolean
        m33OrderConfirmation_ExceedDiscountPct = False
        If vppOrderDiscountExceedPct > 0 Then
            pDiscPct = Math.Round(pDiscPct, 2)
            If pDiscPct > vppOrderDiscountExceedPct Then
                Dim strMsg As String = "Discount " & pDiscPct & " % " & vbCrLf &
                                    "exceeds Order Discount limit of " & vppOrderDiscountExceedPct & " % " & vbCrLf & vbCrLf &
                                    "Do you want to Continue?"
                If MsgBox(strMsg, MsgBoxStyle.YesNo + MsgBoxStyle.DefaultButton2) = MsgBoxResult.Yes Then
                    vpError = False
                    Using f00SecurityCheck As New f00SecurityCheck
                        f00SecurityCheck.Text = "ADMINISTRATOR RIGHT"
                        f00SecurityCheck.lblParameter.Text = "EXCEED DISCOUNT PCT"
                        f00SecurityCheck.ShowDialog()
                        If vpError Then
                            Return True
                        End If
                    End Using
                Else
                    Return True
                End If
            End If
        End If
    End Function

    Public Function m33Order_CheckOrderInvoice(pOrderNo As String) As String
        m33Order_CheckOrderInvoice = ""
        Try
            Dim connStr = vpConnStr
            Using dsSo = cls00Connection.getDataSet("Select * from m02So where Sonumber='" & pOrderNo & "'")
                If RowCount(dsSo) > 0 Then
                    If GetDsValue(dsSo, "SubCompany") <> vpCompanyNo Then
                        connStr = cls00Common.pGetConnstrByCompanyNo(GetDsValue(dsSo, "SubCompany"))
                    End If
                End If
            End Using
            Using ds = cls00Connection.getDataSet("Select VoucherNumber from m02Sales where MainDetRef='" & pOrderNo & "' And PostStatus <>'V' Order by SalesDate Desc", connStr)
                If RowCount(ds) > 0 Then
                    m33Order_CheckOrderInvoice = GetDsValue(ds, "VoucherNumber")
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function m33OrderConfirmation_CheckInvalidVoucher(pVoucherNo As String, pOrderNo As String, pAction As String, Optional pIsSerial As Boolean = False) As Boolean
        m33OrderConfirmation_CheckInvalidVoucher = True
        Dim errorCode = 0
        Using ds = cls00Connection.getDataSet("Select * from m18Voucher where " & If(pIsSerial, "SerialNumber", "VoucherNumber") & "='" & pVoucherNo & "'")
            If RowCount(ds) > 0 Then
                Select Case GetDsValue(ds, "St").ToUpper
                    Case "O"
                        errorCode = 2
                    Case "V"
                        errorCode = 3
                    Case "U"
                        If GetDsValue(ds, "UsedBy") <> pOrderNo Then
                            errorCode = 4
                        Else
                            If pAction = "ADD" Then
                                errorCode = 6
                            End If
                        End If
                End Select
                If errorCode = 0 Then
                    If IsDate(GetDsValue(ds, "ExpiryDate")) Then
                        Dim OrderDateStr = cls00Common.pGetFiledValue("m02SO", "SODate", "SONumber", pOrderNo, vpConnStr)
                        Dim orderDate As Date = Today
                        If IsDate(OrderDateStr) Then
                            orderDate = CDate(OrderDateStr)
                        End If
                        If CDate(GetDsValue(ds, "ExpiryDate")).Date < orderDate Then
                            errorCode = 5
                        End If
                    End If
                End If
            Else
                errorCode = 1
            End If
        End Using
        Dim errorMsg = ""
        Select Case errorCode
            Case 1
                errorMsg = If(pIsSerial, "Serial", "Voucher") & " [" & pVoucherNo & "] " & vbCrLf & "does not exist"
            Case 2
                errorMsg = If(pIsSerial, "Serial", "Voucher") & " [" & pVoucherNo & "] " & vbCrLf & "not yet Issued"
            Case 3
                errorMsg = If(pIsSerial, "Serial", "Voucher") & " [" & pVoucherNo & "] " & vbCrLf & "Voided"
            Case 4
                errorMsg = If(pIsSerial, "Serial", "Voucher") & " [" & pVoucherNo & "] " & vbCrLf & "Used"
            Case 5
                errorMsg = If(pIsSerial, "Serial", "Voucher") & " [" & pVoucherNo & "] " & vbCrLf & "Expired"
            Case 6
                errorMsg = If(pIsSerial, "Serial", "Voucher") & " [" & pVoucherNo & "] " & vbCrLf & "Used in this Order"
        End Select
        If errorCode <> 0 Then
            MsgBox(errorMsg, vbCritical)
            Exit Function
        End If
        m33OrderConfirmation_CheckInvalidVoucher = False
    End Function
    Public Function pGetVoucherNo(pSerialNo As String) As String
        pGetVoucherNo = ""
        Using ds = cls00Connection.getDataSet("Select * from m18Voucher where SerialNumber='" & pSerialNo & "'")
            If RowCount(ds) > 0 Then
                pGetVoucherNo = GetDsValue(ds, "VoucherNumber")
            End If
        End Using
    End Function
    Public Function pGetSoNumber(pCode As String) As String
        pGetSoNumber = ""
        Using ds = cls00Connection.getDataSet("Select * from m02So where Code='" & pCode & "'")
            If RowCount(ds) > 0 Then
                pGetSoNumber = GetDsValue(ds, "SoNumber")
            End If
        End Using
    End Function
    Public Sub pInsertBeginTransaction(pSONumber As String, pDescription As String)
        Dim strSql = "IF NOT EXISTS(SELECT * FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'm33TraceError') 
                            BEGIN CREATE TABLE m33TraceError(
                            [SONumber] NVARCHAR(25),
	                        [Descrip] NVARCHAR(4000),
                            [Code] DECIMAL (18, 0) IDENTITY (1,1),
                            [EntryDate] DATETIME,
                            [EntryStaff] NVARCHAR (25)
                        ) END"
        cls00Connection.UpdateData(strSql)
        strSql = "insert into m33TraceError(SONumber,Descrip,EntryDate,EntryStaff)
                    Values('" & pSONumber & "','" & pDescription & "',GETDATE(),'" & cls00Regional.String_Filter(vpStaffId) & "')"
        cls00Connection.UpdateData(strSql)
    End Sub
    Public Function SubCode_Array(ByVal pModule As String, Optional InclAddon As Boolean = False) As String()
        Dim x() As String
        Dim intSize As Integer = 0

        ReDim Preserve x(intSize) ' Initialize the array if not it will result a null reference when no value is assigned

        Select Case pModule
            Case "ORCONF"
                intSize = 1
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"
                x(1) = "EATS - EATS"
                If InclAddon Then
                    intSize = intSize + 1
                    ReDim Preserve x(intSize)
                    x(intSize) = "EATA - EATS Add-on"
                End If
                intSize = intSize + 2
                ReDim Preserve x(intSize)
                x(intSize - 1) = "EASV - EATS SERVICES"
                x(intSize) = "EAEQ - EATS EQUIPMENTS"
                ' STOCK
                If vpMod1401 = True Then
                    intSize = intSize + 1
                    ReDim Preserve x(intSize)
                    x(intSize) = "STCK - STOCK INVENTORY"
                End If
        End Select
        SubCode_Array = (From str In x Where Not String.IsNullOrEmpty(str) Select str).ToArray
    End Function

    Function SoUpdateToPackingDet(ByVal pSoNumber As String) As Boolean
        SoUpdateToPackingDet = False
        ' m33PackingDet Include m02SoDet SubCode is EATS And EAEQ but SubType <> MENU, On the m33PackingDet DocuType is SOOD and EAEQ
        ' m33PackingDet Include m02SoAccompanyItem, on the m33PackingDet DocuType is ACCI

        'sql for items that are packed in packing module, to avoid deleting and replace
        Dim PackedItemSql = "select pd.code from m33packingdet PD inner join (
	                            select DocuRefNo,DocuSQLCode from m33PackingDet
	                            where DocuRefNo='" & pSoNumber & "'
	                            and isnull(PackedItemID,'') <> ''
	                            and isnull(DocuSQLCode,0) <>0
	                            group by DocuRefNo,DocuSQLCode
                            ) B on PD.DocuRefNo=B.DocuRefNo and PD.DocuSQLCode=B.DocuSQLCode"
        Dim sqlStr = " delete From m33PackingDet where DocuRefNo =N'" & pSoNumber & "' and code not in (" & PackedItemSql & ") ;"
        ' Packing module insert
        PackedItemSql = "select pd.DocuSQLCode from m33packingdet PD inner join (
	                            select DocuRefNo,DocuSQLCode from m33PackingDet
	                            where DocuRefNo='" & pSoNumber & "'
	                            and isnull(PackedItemID,'') <> ''
	                            and isnull(DocuSQLCode,0) <>0
	                            group by DocuRefNo,DocuSQLCode
                            ) B on PD.DocuRefNo=B.DocuRefNo and PD.DocuSQLCode=B.DocuSQLCode"

        'insert every food item into packing
        sqlStr = sqlStr & " insert into m33PackingDet(ItemSequence, ToModule, Pst,Dst,DocuType,DocuRefNo,DocuSQLCode,ItemID,Descp1,Qty,UnitMS,NoPax ,PackedDate, entryDate, 
                                            entryStaff, LastAddEditDate, LastAddEditStaff , KitchenCode)
                            select DISTINCT A.Sequence, 'PACKING' as ToModule,'O' AS PSt , 'O' AS DSt 
                                , case when A.SubCode = 'EATS' then 'SOOD' else A.SubCode end as DocuType
                                , A.SoNumber,A.Code,A.RefType ,A.Description, isnull(A.QuantityOrder,0),A.UnitMs
                                , case when isnull(A.Col1,'')='' then 0 else convert(decimal,A.Col1) end,
                                A.PackedDate, getdate(), '" & vpStaffId & "', getdate(),  '" & vpStaffId & "'
                               , 0 as kitchenCode from m02SoDet A  Inner Join 
                                 m33KitchenTransaction B on A.SoNumber =b.DocuRefNo and A.Code =B.DocuSQLCode   
                                LEFT join m33MenuItem C on A.MenuGroupID = C.MenuGroupID and A.MainRefCode = C.MenuID and a.MenuItemID = C.MenuItem 
                                left join m33ItemPackingSetupDet D on d.PackingID = C.PackingID and (a.QuantityOrder BETWEEN d.QtyOrderFrom and d.QtyOrderTo)                           
                                where 1=1 And A.Sonumber =N'" & pSoNumber & "' And A.SubCode in ('EATS') And A.SubType <> 'MENU' 
                                and A.Code not in (" & PackedItemSql & ");"

        ' insert packing container for every food item using packingID
        sqlStr = sqlStr & " insert into m33PackingDet(ItemSequence, ToModule, Pst,Dst,DocuType,DocuRefNo,DocuSQLCode,ItemID,Descp1,Qty,UnitMS,NoPax ,PackedDate, entryDate,
                                                        entryStaff, LastAddEditDate, LastAddEditStaff , KitchenCode)
                                select DISTINCT A.Sequence, 'COLLECTION' as ToModule,'O' AS PSt , 'O' AS DSt 
                                , case when A.SubCode = 'EATS' then 'SOOD' else A.SubCode end as DocuType
                                , A.SoNumber,A.Code, D.ContainerID ,E.Descrip1
                                , isnull(d.ContainerQty,0),A.UnitMs, case when isnull(A.Col1,'')='' then 0 else convert(decimal,A.Col1) end,A.PackedDate
                                , getdate(), '" & vpStaffId & "', getdate(),  '" & vpStaffId & "'
                               , 0 as kitchenCode from m02SoDet A  Inner Join 
                                 m33KitchenTransaction B on A.SoNumber =b.DocuRefNo and A.Code =B.DocuSQLCode 
                                LEFT join m14Stock C on a.MenuItemID = C.STOCKID 
                                Inner join m33ItemPackingSetupDet D on d.PackingID = C.PackingID and (a.QuantityOrder BETWEEN d.QtyOrderFrom and d.QtyOrderTo)
                                Left Join m14Stock E on D.ContainerID=E.StockID
                                 where 1=1 And A.Sonumber =N'" & pSoNumber & "' And A.SubCode in ('EATS') And A.SubType <> 'MENU'
                                 and A.Code not in (" & PackedItemSql & ");"
        'insert equipment and services into packing
        sqlStr = sqlStr & " insert into m33PackingDet( ItemSequence, Pst,Dst,DocuType,DocuRefNo,DocuSQLCode,ItemID,Descp1,Qty,UnitMS,NoPax ,PackedDate, entryDate,
                                                        entryStaff, LastAddEditDate, LastAddEditStaff , KitchenCode)
                                select DISTINCT A.sequence, 'O' AS PSt , 'O' AS DSt 
                                , A.SubCode
                                , A.SoNumber,A.Code, A.RefType,A.Description
                                , A.QuantityOrder ,A.UnitMs, case when isnull(A.Col1,'')='' then 0 else convert(decimal,A.Col1) end,A.PackedDate
                                , getdate(), '" & vpStaffId & "', getdate(),  '" & vpStaffId & "'
                               , 0 as kitchenCode from m02SoDet A 
                                 where 1=1 And A.Sonumber =N'" & pSoNumber & "' And A.SubCode in ('EAEQ','EASV') And A.SubType <> 'MENU'
                                and A.Code not in (" & PackedItemSql & ");"

        'AccompanyItem
        'insert new AccompanyItem
        sqlStr = sqlStr & "insert into m33PackingDet( ItemSequence, Pst,Dst,DocuType,DocuRefNo,DocuSQLCode,ItemID,Descp1,Qty,UnitMS,NoPax, entryDate, entryStaff,
                                                    LastAddEditDate, LastAddEditStaff )"
        sqlStr = sqlStr & " Select '' as ItemSequence,'O' AS PSt , 'O' AS DSt 
                                , 'ACCI' as DocuType
                                , A.RefSoNumber, A.Code as DocuSQLCode, A.ItemCOde ,B.Descrip1, A.QtyReq, A.UnitMs, A.NoPax, getdate(),
                                '" & vpStaffId & "', getdate(),'" & vpStaffId & "'
                                from m02SOAccompanyItems A Left Join m14Stock B on A.ItemCode=B.StockID
                                where RefSonumber in (SELECT SoNumber FROM m02SO WHERE SoNumber=N'" & pSoNumber & "') ;"

        'PackingSummary
        sqlStr = sqlStr & " DELETE FROM m33PackingSummary Where PackSt = 'O' AND OrderNo = N'" & pSoNumber & "';"
        sqlStr = sqlStr & " insert into m33PackingSummary(OrderNo,DocuType,PackST)
                                select DISTINCT DocuRefNo, DocuType, 'O' from m33PackingDet EXCEPT SELECT orderno, Docutype, 'O' from m33packingsummary;"

        cls00Connection.UpdateData(sqlStr)

        Dim TableID = vppIEatsBuffetDefaultTableID
        Dim TableDescript = cls00Common.pGetFiledValue("m14Stock", "DESCRIP1", "StockID", TableID, vpConnStr)
        Dim ContainersPerTable = vppIEatsContainersPerTable
        If ContainersPerTable > 0 Then
            Dim ds = cls00Connection.getDataSet("select sum(qty) as SumQty from m33PackingDet where DocuRefNo='" & pSoNumber & "' and ToModule='COLLECTION'")
            Dim qty = Math.Ceiling(Val(GetDsValue(ds, "SumQty")) / ContainersPerTable)
            If qty > 0 And TableID <> "" Then
                cls00Connection.UpdateData("insert into m33PackingDet( ItemSequence, Pst,Dst,DocuType,DocuRefNo,DocuSQLCode,ItemID,Descp1,Qty,UnitMS,NoPax, entryDate, entryStaff,
                                                    LastAddEditDate, LastAddEditStaff ) values('', 'O', 'O', 'ACCI', '" & pSoNumber & "', 0 , '" & TableID & "' , '" & TableDescript & "' , " & qty & " , '' , 0 , '" & Now.ToString("yyyy-MM-dd") & "', '" & vpStaffId & "', '" & Now.ToString("yyyy-MM-dd") & "','" & vpStaffId & "')")
            End If
        End If


        SoUpdateToPackingDet = True
    End Function
    Public Sub pReCalDepositValueOnSO(pOrderNo As String, pConnSt As String)
        Using ds = cls00Connection.getDataSet("SELECT isnull(Sum(B.AppliedBase),0) as SumDepo from m02Recv A INNER JOIN m02RecvDet B ON A.VoucherNumber=B.VoucherNumber
            WHERE A.PostStatus='P' AND B.SubCode='DEPO' AND A.PaymentType <> 'CONTRA' AND B.RefType in (SELECT DepositNo from m02Deposit where ModuleX='EATS' AND DocRef='" & pOrderNo & "')", pConnSt)
            If RowCount(ds) > 0 Then
                cls00Connection.UpdateData("Update m02So set DepositValue=" & Format2Value(GetDsValue(ds, "SumDepo")) & " where SoNumber='" & pOrderNo & "'")
            End If
        End Using
    End Sub
End Class
