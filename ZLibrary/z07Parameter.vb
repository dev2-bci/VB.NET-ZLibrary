Option Explicit On

Imports System.Data.SqlClient
Imports System.Drawing

Public Class z07Parameter
    'Dim dsPara As New DataSet, dvPara As DataView, dtPara As DataTable

    Public Function pGetFieldCompulsory(ByVal pModule As String, ByVal pField As String) As Boolean
        pGetFieldCompulsory = False
        Dim ds As DataSet, strSql As String
        Try
            strSql = "SELECT * FROM m07FieldCompulsory where ModuleX = '" & pModule & "' and FieldRequired ='" & pField & "'"
            ds = cls00Connection.getDataSet(strSql)

            pGetFieldCompulsory = IIf(GetDsValue(ds, "isCompulsory") = "", False, GetDsValue(ds, "isCompulsory"))
            ds.Clear()
            ds = Nothing
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub pUpdateFieldCompulsory(ByVal pModule As String, ByVal pField As String, ByVal pIsCompulsory As Integer)
        Dim strSql As String
        Try
            strSql = "Update m07FieldCompulsory Set IsCompulsory =" & pIsCompulsory & " where ModuleX = '" & pModule & "' and Fieldrequired = '" & pField & "' "
            cls00Connection.UpdateData(strSql)

        Catch ex As Exception
            Throw ex
        End Try
    End Sub



    Public Function Parameter_Retrieve(ByVal pName As String) As String
        Parameter_Retrieve = ""
        Dim ds As DataSet, strSql As String

        Try
            strSql = "SELECT * FROM m07Parameter WHERE Name = '" & cls00Regional.String_Filter(pName) & "' "
            ds = cls00Connection.getDataSet(strSql, vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then
                Parameter_Retrieve = ds.Tables(0).Rows(0)!Value.ToString
            End If

            ds.Clear()
            ds = Nothing
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function Parameter_Retrieve_SubComp(ByVal pName As String) As String
        Parameter_Retrieve_SubComp = ""
        If vpConnStrComp = "" Then Exit Function
        Dim ds As DataSet, strSql As String

        Try
            strSql = "SELECT * FROM m07Parameter WHERE Name = '" & cls00Regional.String_Filter(pName) & "' "
            ds = cls00Connection.getDataSet(strSql, vpConnStrComp)
            If ds.Tables(0).Rows.Count > 0 Then
                Parameter_Retrieve_SubComp = ds.Tables(0).Rows(0)!Value.ToString
            End If

            ds.Clear()
            ds = Nothing
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Function

    Private Sub pGetScreenColors()
        Try
            If vpConnStr = "" Then Exit Sub
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select * from m07ColorSetup where EffectRange='Company'")
            vTBReadOnlyColor = SystemColors.Info
            vTBEditableColor = Color.Wheat
            vScreenBackColor = SystemColors.Control
            If vppSysFormColour.Trim <> "" Then vScreenBackColor = ColorTranslator.FromHtml(vppSysFormColour)

            vButtonColor = SystemColors.AppWorkspace
            vGridOddLine = SystemColors.Window
            vGridEvenLine = Color.PowderBlue
            vGridHighlight = SystemColors.Highlight
            vGridHighlightFont = SystemColors.HighlightText

            If RowCount(dsTemp) > 0 Then

                If GetDsValue(dsTemp, "TextBoxReadOnly").Trim <> "" Then
                    vTBReadOnlyColor = ColorTranslator.FromHtml(GetDsValue(dsTemp, "TextBoxReadOnly"))
                End If
                If GetDsValue(dsTemp, "TextBoxEditable").Trim <> "" Then
                    vTBEditableColor = ColorTranslator.FromHtml(GetDsValue(dsTemp, "TextBoxEditable"))
                End If
                If GetDsValue(dsTemp, "ScreenBackColor").Trim <> "" Then
                    vScreenBackColor = ColorTranslator.FromHtml(GetDsValue(dsTemp, "ScreenBackColor"))
                End If
                If GetDsValue(dsTemp, "ButtonColor").Trim <> "" Then
                    vButtonColor = ColorTranslator.FromHtml(GetDsValue(dsTemp, "ButtonColor"))
                End If
                If GetDsValue(dsTemp, "GridOddLine").Trim <> "" Then
                    vGridOddLine = ColorTranslator.FromHtml(GetDsValue(dsTemp, "GridOddLine"))
                End If
                If GetDsValue(dsTemp, "GridEvenLine").Trim <> "" Then
                    vGridEvenLine = ColorTranslator.FromHtml(GetDsValue(dsTemp, "GridEvenLine"))
                End If
                If GetDsValue(dsTemp, "GridHighlight").Trim <> "" Then
                    vGridHighlight = ColorTranslator.FromHtml(GetDsValue(dsTemp, "GridHighlight"))
                End If
                If GetDsValue(dsTemp, "GridHighlightFont").Trim <> "" Then
                    vGridHighlightFont = ColorTranslator.FromHtml(GetDsValue(dsTemp, "GridHighlightFont"))
                End If
            End If
        Catch ex As Exception

        End Try

    End Sub

    Public Sub Parameter_Retrieve()
        Call pGetScreenColors()
    End Sub

    Private Sub pGetAutoBiddingModuleSetup()
        Try
            Dim vDs35autobidmodulesetup As New DataSet
            vDs35autobidmodulesetup = cls00Connection.getDataSet("select * from m35AutoBidModuleSetup")
            If RowCount(vDs35autobidmodulesetup) > 0 Then
                vppFrontCameraName = GetDsValue(vDs35autobidmodulesetup, "FrontCameraName")
                vppRearCameraName = GetDsValue(vDs35autobidmodulesetup, "RearCameraName")
                vppInternalCameraName = GetDsValue(vDs35autobidmodulesetup, "InternalCameraName")
                vppInspectionPathImage = GetDsValue(vDs35autobidmodulesetup, "InspectionPathImage")
                vppInspectionPathReport = GetDsValue(vDs35autobidmodulesetup, "InspectionPathReport")
            End If
            vDs35autobidmodulesetup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetTingkatSetup> " & ex.Message)
        End Try
    End Sub

    Private Sub pGetContactsModuleSetup()
        Try
            Dim vDs03ContactsSetup As New DataSet
            vDs03ContactsSetup = cls00Connection.getDataSet("select * from m03ContactsSetup")
            If RowCount(vDs03ContactsSetup) > 0 Then

                If GetDsValue(vDs03ContactsSetup, "CompDefAutoEmailServ") <> "" Then vppCompDefAutoEmailServ = GetDsValue(vDs03ContactsSetup, "CompDefAutoEmailServ")
                If GetDsValue(vDs03ContactsSetup, "NewAddedCompanyWithCompanyDefaultLedger") <> "" Then vppNewAddedCompanyWithCompanyDefaultLedger = GetDsValue(vDs03ContactsSetup, "NewAddedCompanyWithCompanyDefaultLedger")
                If GetDsValue(vDs03ContactsSetup, "PersDefAutoEmailServ") <> "" Then vppPersDefAutoEmailServ = GetDsValue(vDs03ContactsSetup, "PersDefAutoEmailServ")

                vppCompDefRptFormatServ = GetDsValue(vDs03ContactsSetup, "CompDefRptFormatServ")
                vppPersDefRptFormatServ = GetDsValue(vDs03ContactsSetup, "PersDefRptFormatServ")
            End If
            vDs03ContactsSetup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetTingkatSetup> " & ex.Message)
        End Try
    End Sub
    Private Sub pGetTingkatSetup()
        Try
            Dim vDs33TingkatSetup As New DataSet
            vDs33TingkatSetup = cls00Connection.getDataSet("select * from m33TingkatSetup")
            If RowCount(vDs33TingkatSetup) > 0 Then

                If GetDsValue(vDs33TingkatSetup, "Breakfast") <> "" Then vppTingkatBreakfast = GetDsValue(vDs33TingkatSetup, "Breakfast")
                If GetDsValue(vDs33TingkatSetup, "Lunch") <> "" Then vppTingkatLunch = GetDsValue(vDs33TingkatSetup, "Lunch")
                If GetDsValue(vDs33TingkatSetup, "Dinner") <> "" Then vppTingkatDinner = GetDsValue(vDs33TingkatSetup, "Dinner")
                If GetDsValue(vDs33TingkatSetup, "Supper") <> "" Then vppTingkatSupper = GetDsValue(vDs33TingkatSetup, "Supper")
                If GetDsValue(vDs33TingkatSetup, "Mon") <> "" Then vppTingkatMon = GetDsValue(vDs33TingkatSetup, "Mon")
                If GetDsValue(vDs33TingkatSetup, "Tue") <> "" Then vppTingkatTue = GetDsValue(vDs33TingkatSetup, "Tue")
                If GetDsValue(vDs33TingkatSetup, "Wed") <> "" Then vppTingkatWed = GetDsValue(vDs33TingkatSetup, "Wed")
                If GetDsValue(vDs33TingkatSetup, "Thu") <> "" Then vppTingkatThu = GetDsValue(vDs33TingkatSetup, "Thu")
                If GetDsValue(vDs33TingkatSetup, "Fri") <> "" Then vppTingkatFri = GetDsValue(vDs33TingkatSetup, "Fri")
                If GetDsValue(vDs33TingkatSetup, "Sat") <> "" Then vppTingkatSat = GetDsValue(vDs33TingkatSetup, "Sat")
                If GetDsValue(vDs33TingkatSetup, "Sun") <> "" Then vppTingkatSun = GetDsValue(vDs33TingkatSetup, "Sun")
                If GetDsValue(vDs33TingkatSetup, "Holiday") <> "" Then vppTingkatHoliday = GetDsValue(vDs33TingkatSetup, "Holiday")
                If GetDsValue(vDs33TingkatSetup, "GeneOrderForNonSelDays") <> "" Then vppTingkatGeneOrderForNonSelDays = GetDsValue(vDs33TingkatSetup, "GeneOrderForNonSelDays")
                If GetDsValue(vDs33TingkatSetup, "GeneOrderForSkipDate") <> "" Then vppTingkatGeneOrderForSkipDate = GetDsValue(vDs33TingkatSetup, "GeneOrderForSkipDate")
                If GetDsValue(vDs33TingkatSetup, "GenPrintInvMassRenew") <> "" Then vppTingkatGenPrintInvMassRenew = GetDsValue(vDs33TingkatSetup, "GenPrintInvMassRenew")
                If GetDsValue(vDs33TingkatSetup, "AdvancePayment") <> "" Then vppTingkatAdvancePayment = GetDsValue(vDs33TingkatSetup, "AdvancePayment")
                If GetDsValue(vDs33TingkatSetup, "chkContractLastDayPackType") <> "" Then vppChkContractLastDayPackType = GetDsValue(vDs33TingkatSetup, "chkContractLastDayPackType")
                If GetDsValue(vDs33TingkatSetup, "chkDoNotDefPriceWhenSelMenu") <> "" Then vppDoNotDefPriceWhenSelMenu = GetDsValue(vDs33TingkatSetup, "chkDoNotDefPriceWhenSelMenu")
                If GetDsValue(vDs33TingkatSetup, "chkCombineUnpaidInvoiceTogether") <> "" Then vppCombineUnpaidInvoiceTogether = GetDsValue(vDs33TingkatSetup, "chkCombineUnpaidInvoiceTogether")

                vppTingkatCycleDays = Val(GetDsValue(vDs33TingkatSetup, "CycleDays"))
                vppTingkatRiceUnitPrice = Val(GetDsValue(vDs33TingkatSetup, "RiceUnitPrice"))
                vppBreakfastLedgerCode = GetDsValue(vDs33TingkatSetup, "BreakfastLedgerCode")
                vppContractLastDayPackType = GetDsValue(vDs33TingkatSetup, "ContractLastDayPackType")
                vppMassGeneBillRptFormat = GetDsValue(vDs33TingkatSetup, "MassGeneBillRptFormat")
                vppLunchLedgerCode = GetDsValue(vDs33TingkatSetup, "LunchLedgerCode")
                vppDinnerLedgerCode = GetDsValue(vDs33TingkatSetup, "DinnerLedgerCode")
                vppSupperLedgerCode = GetDsValue(vDs33TingkatSetup, "SupperLedgerCode")
            End If
            vDs33TingkatSetup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetTingkatSetup> " & ex.Message)
        End Try
    End Sub

    Private Sub pGetMealSupplySetup()
        Try
            Dim vDs21Setup As New DataSet
            vDs21Setup = cls00Connection.getDataSet("select * from m33MealSuppSetup")
            If RowCount(vDs21Setup) > 0 Then
                vppMealSuppSlot1Time = GetDsValue(vDs21Setup, "Slot1Time")
                vppMealSuppSlot2Time = GetDsValue(vDs21Setup, "Slot2Time")
                vppMealSuppSlot3Time = GetDsValue(vDs21Setup, "Slot3Time")
                vppMealSuppSlot4Time = GetDsValue(vDs21Setup, "Slot4Time")
                vppMealSuppSlot5Time = GetDsValue(vDs21Setup, "Slot5Time")
                vppMealSuppSlot6Time = GetDsValue(vDs21Setup, "Slot6Time")
                vppMealSuppSlot7Time = GetDsValue(vDs21Setup, "Slot7Time")
                vppMealSuppSlot8Time = GetDsValue(vDs21Setup, "Slot8Time")
                vppMealSuppSlot1Name = GetDsValue(vDs21Setup, "Slot1Name")
                vppMealSuppSlot2Name = GetDsValue(vDs21Setup, "Slot2Name")
                vppMealSuppSlot3Name = GetDsValue(vDs21Setup, "Slot3Name")
                vppMealSuppSlot4Name = GetDsValue(vDs21Setup, "Slot4Name")
                vppMealSuppSlot5Name = GetDsValue(vDs21Setup, "Slot5Name")
                vppMealSuppSlot6Name = GetDsValue(vDs21Setup, "Slot6Name")
                vppMealSuppSlot7Name = GetDsValue(vDs21Setup, "Slot7Name")
                vppMealSuppSlot8Name = GetDsValue(vDs21Setup, "Slot8Name")
                vppMealSuppSlot1PriceLevel = GetDsValue(vDs21Setup, "Slot1PriceLevel")
                vppMealSuppSlot2PriceLevel = GetDsValue(vDs21Setup, "Slot2PriceLevel")
                vppMealSuppSlot3PriceLevel = GetDsValue(vDs21Setup, "Slot3PriceLevel")
                vppMealSuppSlot4PriceLevel = GetDsValue(vDs21Setup, "Slot4PriceLevel")
                vppMealSuppSlot5PriceLevel = GetDsValue(vDs21Setup, "Slot5PriceLevel")
                vppMealSuppSlot6PriceLevel = GetDsValue(vDs21Setup, "Slot6PriceLevel")
                vppMealSuppSlot7PriceLevel = GetDsValue(vDs21Setup, "Slot7PriceLevel")
                vppMealSuppSlot8PriceLevel = GetDsValue(vDs21Setup, "Slot8PriceLevel")
                vppDefautQtyPack = Val(GetDsValue(vDs21Setup, "DefautQtyPack"))
                vppBillMonthlyLedgerCode = GetDsValue(vDs21Setup, "BillMonthlyLedgerCode")
                vppTotalDiscountLedgerCode = GetDsValue(vDs21Setup, "TotalDiscountLedgerCode")
                vppMealSupplyTotalDiscount = GetDsValue(vDs21Setup, "TotalDiscount")
                vppDiscountMainSlot = Val(GetDsValue(vDs21Setup, "DiscountMainSlot"))
                vppContractPricing = GetDsValue(vDs21Setup, "ContractPricing")
                If GetDsValue(vDs21Setup, "Mon") <> "" Then vppMealSuppMon = GetDsValue(vDs21Setup, "Mon")
                If GetDsValue(vDs21Setup, "Tue") <> "" Then vppMealSuppTue = GetDsValue(vDs21Setup, "Tue")
                If GetDsValue(vDs21Setup, "Wed") <> "" Then vppMealSuppWed = GetDsValue(vDs21Setup, "Wed")
                If GetDsValue(vDs21Setup, "Thu") <> "" Then vppMealSuppThu = GetDsValue(vDs21Setup, "Thu")
                If GetDsValue(vDs21Setup, "Fri") <> "" Then vppMealSuppFri = GetDsValue(vDs21Setup, "Fri")
                If GetDsValue(vDs21Setup, "Sat") <> "" Then vppMealSuppSat = GetDsValue(vDs21Setup, "Sat")
                If GetDsValue(vDs21Setup, "Sun") <> "" Then vppMealSuppSun = GetDsValue(vDs21Setup, "Sun")
                If GetDsValue(vDs21Setup, "Ho") <> "" Then vppMealSuppHo = GetDsValue(vDs21Setup, "Ho")

                vppCompulsoryVehicleNo = IIf(GetDsValue(vDs21Setup, "CompulsoryVehicleNo") = "", False, GetDsValue(vDs21Setup, "CompulsoryVehicleNo"))
                vppCompulsoryDeliveryStaff = IIf(GetDsValue(vDs21Setup, "CompulsoryDeliveryStaff") = "", False, GetDsValue(vDs21Setup, "CompulsoryDeliveryStaff"))
            End If
            vDs21Setup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetRentalModuleSetup> " & ex.Message)
        End Try
    End Sub
    Private Sub pGetEDocumentApprovalSetup()
        Dim dsTemp As New DataSet
        Try
            dsTemp = cls00Connection.getDataSet("select * from m07EDocumentApprovalSetup ")
            If RowCount(dsTemp) > 0 Then

                If GetDsValue(dsTemp, "IndicateSubmitTo") <> "" Then vppIndicateSubmitTo = GetDsValue(dsTemp, "IndicateSubmitTo")

            End If
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetEDocumentApprovalSetup> " & ex.Message)
        Finally
            dsTemp.Dispose()
        End Try
    End Sub
    Private Sub pGetRentalModuleSetup()
        Try
            Dim vDs21Setup As New DataSet
            vDs21Setup = cls00Connection.getDataSet("select * from m21RentalModuleSetup")
            If RowCount(vDs21Setup) > 0 Then
                If GetDsValue(vDs21Setup, "CompulsoryContractType") <> "" Then vppCompulsoryContractType = GetDsValue(vDs21Setup, "CompulsoryContractType")
                If GetDsValue(vDs21Setup, "StopSaveCOECertExpiry") <> "" Then vppStopSaveCOECertExpiry = GetDsValue(vDs21Setup, "StopSaveCOECertExpiry")
                If GetDsValue(vDs21Setup, "CheckSourceDocAvalilableRECN") <> "" Then vppCheckSourceDocAvalilableRECN = GetDsValue(vDs21Setup, "CheckSourceDocAvalilableRECN")
                If GetDsValue(vDs21Setup, "CheckSourceDocAvalilableREPL") <> "" Then vppCheckSourceDocAvalilableREPL = GetDsValue(vDs21Setup, "CheckSourceDocAvalilableREPL")
                If GetDsValue(vDs21Setup, "AmendDriverAddEDocument") <> "" Then vppAmendDriverAddEDocument = GetDsValue(vDs21Setup, "AmendDriverAddEDocument")
                If GetDsValue(vDs21Setup, "ExcludeDepreciationFromPL") <> "" Then vppExcludeDepreciationFromPL = GetDsValue(vDs21Setup, "ExcludeDepreciationFromPL")
                If GetDsValue(vDs21Setup, "SchBillPeriodBasedOnBillToDate") <> "" Then vppSchBillPeriodBasedOnBillToDate = GetDsValue(vDs21Setup, "SchBillPeriodBasedOnBillToDate")
                vppDriverAgeRestrictAction = GetDsValue(vDs21Setup, "DriverAgeRestrictAction")
                vppRentalContractDocType = GetDsValue(vDs21Setup, "RentalContractDocType")
                vppRentalDepositLedger = GetDsValue(vDs21Setup, "DepositLedgerRental")
                vppRentalMonthDays = GetDsValue(vDs21Setup, "MonthDay")
                vppRentalNextServiceDate = Val(GetDsValue(vDs21Setup, "NextServiceDate"))
                vppRentalNextServiceMeter = Val(GetDsValue(vDs21Setup, "NextServiceMeter"))
                vppRentalDriverAgeFrom = Val(GetDsValue(vDs21Setup, "DriverAgeFrom"))
                vppRentalDriverAgeTo = Val(GetDsValue(vDs21Setup, "DriverAgeTo"))
                vppPathImageRentalItemStatus = GetDsValue(vDs21Setup, "PathImageRentalItemStatus")
                If GetDsValue(vDs21Setup, "ApprovalMalaysiaEntry") <> "" Then vppApprovalMalaysiaEntry = GetDsValue(vDs21Setup, "ApprovalMalaysiaEntry")
            End If
            vDs21Setup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetRentalModuleSetup> " & ex.Message)
        End Try
    End Sub
    Private Sub pGetIEatsModuleSetup()
        Try
            Dim vDs33Setup As New DataSet
            vDs33Setup = cls00Connection.getDataSet("select * from m33Setup")
            If RowCount(vDs33Setup) > 0 Then
                If GetDsValue(vDs33Setup, "ChangeSalesmanToUpdateStaff") <> "" Then vppChangeSalesmanToUpdateStaff = GetDsValue(vDs33Setup, "ChangeSalesmanToUpdateStaff")
                If GetDsValue(vDs33Setup, "LostFocusPromptSelection") <> "" Then vppLostFocusPromptSelection = GetDsValue(vDs33Setup, "LostFocusPromptSelection")
                If GetDsValue(vDs33Setup, "chkOSOrderSortByPostal") <> "" Then vppOSOrderSortByPostal = GetDsValue(vDs33Setup, "chkOSOrderSortByPostal")
                If GetDsValue(vDs33Setup, "chkReverseNotMergeSO") <> "" Then vppReverseNotMergeSO = GetDsValue(vDs33Setup, "chkReverseNotMergeSO")
                If GetDsValue(vDs33Setup, "OCpARetNo") <> "" Then vppSalesDateRetention = GetDsValue(vDs33Setup, "OCpARetNo")
                If GetDsValue(vDs33Setup, "NoOverwriteP") <> "" Then vppNoOverwriteP = GetDsValue(vDs33Setup, "NoOverwriteP")
                If GetDsValue(vDs33Setup, "SetInvoiceDateSameasEventDate") <> "" Then vppSetInvoiceDateSameasEventDate = GetDsValue(vDs33Setup, "SetInvoiceDateSameasEventDate")
                If GetDsValue(vDs33Setup, "DisplayBillingAddrBeforeEventAddr") <> "" Then vppDisplayBillingAddrBeforeEventAddr = GetDsValue(vDs33Setup, "DisplayBillingAddrBeforeEventAddr")
                If GetDsValue(vDs33Setup, "UpdateAndPostAccount") <> "" Then vppUpdateAndPostAccount = GetDsValue(vDs33Setup, "UpdateAndPostAccount")
                If GetDsValue(vDs33Setup, "UpdateAndPostKitchen") <> "" Then vppUpdateAndPostKitchen = GetDsValue(vDs33Setup, "UpdateAndPostKitchen")
                If GetDsValue(vDs33Setup, "PostAccountAndPrint") <> "" Then vppPostAccountAndPrint = GetDsValue(vDs33Setup, "PostAccountAndPrint")

                If GetDsValue(vDs33Setup, "DonotPromptMenuItemScreen") <> "" Then vppDonotPromptMenuItemScreen = GetDsValue(vDs33Setup, "DonotPromptMenuItemScreen")
                If GetDsValue(vDs33Setup, "PrintMultiReport") <> "" Then vppPrintMultiReport = GetDsValue(vDs33Setup, "PrintMultiReport")
                vppSODetailOrder = GetDsValue(vDs33Setup, "SODetailOrder")
                vppDirectPrintingDuplex = GetDsValue(vDs33Setup, "DirectPrintingDuplex")
                vppOrderDisplayTimeByFoodItemRptFormat = GetDsValue(vDs33Setup, "OrderDisplayTimeByFoodItemRptFormat")
                vppOrderConfirmationPrefix = GetDsValue(vDs33Setup, "OrderConfirmationPrefix")
                vppSODetailMenuDesc = GetDsValue(vDs33Setup, "SODetailMenuDesc")
                vppOPrexWidth = Val(GetDsValue(vDs33Setup, "OPrexWidth"))
                vppPrintMultiReportFormat = GetDsValue(vDs33Setup, "PrintMultiReportFormat")
            End If
            vDs33Setup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetIEatsModuleSetup> " & ex.Message)
        End Try
    End Sub

    Private Sub pGetSalesModuleSetup()
        Dim vDsSetup As New DataSet
        vDsSetup = cls00Connection.getDataSet("select * from m02AccSetup")
        If RowCount(vDsSetup) > 0 Then
            If GetDsValue(vDsSetup, "PrintMultiReport") <> "" Then vppPrintMultiReportSales = GetDsValue(vDsSetup, "PrintMultiReport")
            vppPrintMultiReportFormatSales = GetDsValue(vDsSetup, "PrintMultiReportFormat")
        End If
    End Sub

    Private Sub pZPayrollModuleSetup()
        Try
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select * from m22payrollmodulesetup")
            If RowCount(dsTemp) > 0 Then

                vpptxtPayRevCurrDecPt = Val(GetDsValue(dsTemp, "PayRevCurrDecPt"))
                vpptxtPayRevRateDecPt = Val(GetDsValue(dsTemp, "PayRevRateDecPt"))
                vppIncentiveMS = GetDsValue(dsTemp, "IncentiveMS")

            End If
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pZPayrollModuleSetup> " & ex.Message)
        End Try
    End Sub

    Private Sub pZPOSModuleSetup()
        Try
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select * from m18possetup")
            If RowCount(dsTemp) > 0 Then

                If GetDsValue(dsTemp, "salesinvoiceprintpreview") <> "" Then vppSalesInvoicePrintPreview = GetDsValue(dsTemp, "salesinvoiceprintpreview")
                vppPosLedgerPvou = GetDsValue(dsTemp, "PosLedgerPvou")
                vppPosSubLedgerPvou = GetDsValue(dsTemp, "PosSubLedgerPvou")
                vppPosLedgerPmtf = GetDsValue(dsTemp, "PosLedgerPmtf")
                vppPosLedgerForeitVoucher = GetDsValue(dsTemp, "PosLedgerForeitVoucher")

            End If
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pZPayrollModuleSetup> " & ex.Message)
        End Try
    End Sub

    Private Sub pZAccountModuleSetup()
        Try
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select * from m02AccSetup")
            If RowCount(dsTemp) > 0 Then

                vppContraRecvBankID = GetDsValue(dsTemp, "ContraRecvBankID")
                vppContraRecvPayType = GetDsValue(dsTemp, "ContraRecvPayType")
                vppContraRecvRef = GetDsValue(dsTemp, "ContraRecvRef")
                vppContraPayvBankID = GetDsValue(dsTemp, "ContraPayvBankID")
                vppContraPayvPayType = GetDsValue(dsTemp, "ContraPayvPayType")
                vppContraPayvRef = GetDsValue(dsTemp, "ContraPayvRef")
                vppSoDefaultSubCode = GetDsValue(dsTemp, "SoDefaultSubCode")
                vppQuotationDefaultSubCode = GetDsValue(dsTemp, "QuotationDefaultSubCode")
                vppRefType = GetDsValue(dsTemp, "RefType")
                vppPrinterNameCustomerInvoice = GetDsValue(dsTemp, "PrinterNameCustomerInvoice")
                vppPrinterNameSo = GetDsValue(dsTemp, "PrinterNameSo")
                vppRevaluationRefMonitor = GetDsValue(dsTemp, "RevaluationRefMonitor")
                vppDiscRefMonitorAR = GetDsValue(dsTemp, "DiscRefMonitorAR")

                vppPrinterNameQuotation = GetDsValue(dsTemp, "PrinterNameQuotation")
                vppPaperSizeQuotation = GetDsValue(dsTemp, "PaperSizeQuotation")
                vppPaperSizeSo = GetDsValue(dsTemp, "PaperSizeSo")
                vppMainCompContactID = GetDsValue(dsTemp, "MainCompContactID")
                vppSubCompContactID = GetDsValue(dsTemp, "SubCompContactID")
                vppMainCompBillLedger = GetDsValue(dsTemp, "MainCompBillLedger")
                vppSubCompPriceLevel = GetDsValue(dsTemp, "SubCompPriceLevel")
                vppMainCompSalesLedger = GetDsValue(dsTemp, "MainCompSalesLedger")
                vppDiscNotesRefType = GetDsValue(dsTemp, "DiscNotesRefType")
                vppDiscNotesDiscPct = Format2Value(GetDsValue(dsTemp, "DiscNotesDiscPct"))
                If GetDsValue(dsTemp, "DelBankTranUnBank") <> "" Then vppDelBankTranUnBank = GetDsValue(dsTemp, "DelBankTranUnBank")
                If GetDsValue(dsTemp, "DelBankTranMassUnBank") <> "" Then vppDelBankTranMassUnBank = GetDsValue(dsTemp, "DelBankTranMassUnBank")
                If GetDsValue(dsTemp, "RecalLedgerPrintBankRecon") <> "" Then vppRecalLedgerPrintBankRecon = GetDsValue(dsTemp, "RecalLedgerPrintBankRecon")
                If GetDsValue(dsTemp, "HideLedgerBalOnTran") <> "" Then vppHideLedgerBalOnTran = GetDsValue(dsTemp, "HideLedgerBalOnTran")
                If GetDsValue(dsTemp, "chkSearchContIDByContNo") <> "" Then vppSearchContIDByContNo = GetDsValue(dsTemp, "chkSearchContIDByContNo")
                If GetDsValue(dsTemp, "chkSearchContIDByPostal") <> "" Then vppSearchContIDByPostal = GetDsValue(dsTemp, "chkSearchContIDByPostal")
                If GetDsValue(dsTemp, "chkGoGLForBank") <> "" Then vppGoGLForBank = GetDsValue(dsTemp, "chkGoGLForBank")
                If GetDsValue(dsTemp, "chkDefBankDateAsDocDate") <> "" Then vppDefBankDateAsDocDate = GetDsValue(dsTemp, "chkDefBankDateAsDocDate")
                If GetDsValue(dsTemp, "InsertONDate") <> "" Then vppInsertONDate = GetDsValue(dsTemp, "InsertONDate")
                If GetDsValue(dsTemp, "DefDeliveryAdd") <> "" Then vppDefDeliveryAdd = GetDsValue(dsTemp, "DefDeliveryAdd")
                If GetDsValue(dsTemp, "CompulsoryContactID") <> "" Then vppCompulsoryContactID = GetDsValue(dsTemp, "CompulsoryContactID")

                If GetDsValue(dsTemp, "AddCOAGenerateReferenceMon") <> "" Then vppAddCOAGenerateReferenceMon = GetDsValue(dsTemp, "AddCOAGenerateReferenceMon")

                If GetDsValue(dsTemp, "chkDefineDecimalOnQty") <> "" Then vppchkDefineDecimalOnQty = GetDsValue(dsTemp, "chkDefineDecimalOnQty")

                If GetDsValue(dsTemp, "chkACCTSaveDetDirectCloseScreen") <> "" Then vppACCTSaveDetDirectCloseScreen = GetDsValue(dsTemp, "chkACCTSaveDetDirectCloseScreen")
                If GetDsValue(dsTemp, "chkACCTCancelDetDirectCloseScreen") <> "" Then vppACCTCancelDetDirectCloseScreen = GetDsValue(dsTemp, "chkACCTCancelDetDirectCloseScreen")

                If GetDsValue(dsTemp, "PONotShowCR") <> "" Then vppPONotShowCR = GetDsValue(dsTemp, "PONotShowCR")
                If GetDsValue(dsTemp, "SONotShowCR") <> "" Then vppSONotShowCR = GetDsValue(dsTemp, "SONotShowCR")
                If GetDsValue(dsTemp, "PoPrintCounter") <> "" Then vppPoPrintCounter = GetDsValue(dsTemp, "PoPrintCounter")
                If GetDsValue(dsTemp, "SoPrintCounter") <> "" Then vppSoPrintCounter = GetDsValue(dsTemp, "SoPrintCounter")
                If GetDsValue(dsTemp, "POOrderByDateAndDocNo") <> "" Then vppPOOrderByDateAndDocNo = GetDsValue(dsTemp, "POOrderByDateAndDocNo")
                If GetDsValue(dsTemp, "SOOrderByDateAndDocNo") <> "" Then vppSOOrderByDateAndDocNo = GetDsValue(dsTemp, "SOOrderByDateAndDocNo")
                If GetDsValue(dsTemp, "chkCompulsoryContactInfoWhenUpdate") <> "" Then vppCompulsoryContactInfoWhenUpdate = GetDsValue(dsTemp, "chkCompulsoryContactInfoWhenUpdate")
                If GetDsValue(dsTemp, "POFocusOnCustCode") <> "" Then vppPOFocusOnCustCode = GetDsValue(dsTemp, "POFocusOnCustCode")
                If GetDsValue(dsTemp, "SOFocusOnCustCode") <> "" Then vppSOFocusOnCustCode = GetDsValue(dsTemp, "SOFocusOnCustCode")
                If GetDsValue(dsTemp, "chkConfirmSoGenerateJobOrder") <> "" Then vppConfirmSoGenerateJobOrder = GetDsValue(dsTemp, "chkConfirmSoGenerateJobOrder")
                If GetDsValue(dsTemp, "chkDefaultShowUnprocessedRecord") <> "" Then vppDefaultShowUnprocessedRecord = GetDsValue(dsTemp, "chkDefaultShowUnprocessedRecord")
                If GetDsValue(dsTemp, "chkPrintWithStockImage") <> "" Then vppPrintWithStockImage = GetDsValue(dsTemp, "chkPrintWithStockImage")
                If GetDsValue(dsTemp, "chkPrintWithInvoiceImage") <> "" Then vppPrintWithInvoiceImage = GetDsValue(dsTemp, "chkPrintWithInvoiceImage")
                If GetDsValue(dsTemp, "DefShowTodayTrans") <> "" Then vppDefShowTodayTrans = GetDsValue(dsTemp, "DefShowTodayTrans")

                If GetDsValue(dsTemp, "chkOrderByDateAndDocNoSales") <> "" Then vppOrderByDateAndDocNoSales = GetDsValue(dsTemp, "chkOrderByDateAndDocNoSales")
                If GetDsValue(dsTemp, "chkOrderByDateAndDocNoPayable") <> "" Then vppOrderByDateAndDocNoPayable = GetDsValue(dsTemp, "chkOrderByDateAndDocNoPayable")
                If GetDsValue(dsTemp, "chkOrderByDateAndDocNoPayment") <> "" Then vppOrderByDateAndDocNoPayment = GetDsValue(dsTemp, "chkOrderByDateAndDocNoPayment")
                If GetDsValue(dsTemp, "chkOrderByDateAndDocNoReceipt") <> "" Then vppOrderByDateAndDocNoReceipt = GetDsValue(dsTemp, "chkOrderByDateAndDocNoReceipt")

                If GetDsValue(dsTemp, "QuotationOrderByDateAndDocNo") <> "" Then vppQuotationOrderByDateAndDocNo = GetDsValue(dsTemp, "QuotationOrderByDateAndDocNo")
                If GetDsValue(dsTemp, "QuotationOrderByDocNo") <> "" Then vppQuotationOrderByDocNo = GetDsValue(dsTemp, "QuotationOrderByDocNo")
                If GetDsValue(dsTemp, "JrnvOrderByDocNo") <> "" Then vppJrnvOrderByDocNo = GetDsValue(dsTemp, "JrnvOrderByDocNo")
                If GetDsValue(dsTemp, "JrnvOrderByDateAndDocNo") <> "" Then vppJrnvOrderByDateAndDocNo = GetDsValue(dsTemp, "JrnvOrderByDateAndDocNo")
                If GetDsValue(dsTemp, "chkNoticeCurrencyRateNotExists") <> "" Then vppNoticeCurrencyRateNotExists = GetDsValue(dsTemp, "chkNoticeCurrencyRateNotExists")
                If GetDsValue(dsTemp, "chkDefaultPreviouceYearCurrencyRate") <> "" Then vppDefaultPreviouceYearCurrencyRate = GetDsValue(dsTemp, "chkDefaultPreviouceYearCurrencyRate")
                If GetDsValue(dsTemp, "chkOrderByDocNoSales") <> "" Then vppOrderByDocNoSales = GetDsValue(dsTemp, "chkOrderByDocNoSales")
                If GetDsValue(dsTemp, "POOrderByDocNo") <> "" Then vppPOOrderByDocNo = GetDsValue(dsTemp, "POOrderByDocNo")
                If GetDsValue(dsTemp, "SOOrderByDocNo") <> "" Then vppSOOrderByDocNo = GetDsValue(dsTemp, "SOOrderByDocNo")
                If GetDsValue(dsTemp, "chkOrderByDocNoPayable") <> "" Then vppOrderByDocNoPayable = GetDsValue(dsTemp, "chkOrderByDocNoPayable")
                If GetDsValue(dsTemp, "chkOrderByDocNoPayment") <> "" Then vppOrderByDocNoPayment = GetDsValue(dsTemp, "chkOrderByDocNoPayment")
                If GetDsValue(dsTemp, "chkOrderByDocNoReceipt") <> "" Then vppOrderByDocNoReceipt = GetDsValue(dsTemp, "chkOrderByDocNoReceipt")

                If GetDsValue(dsTemp, "chkQuotationPrintPreview") <> "" Then vppQuotationPrintPreview = GetDsValue(dsTemp, "chkQuotationPrintPreview")
                If GetDsValue(dsTemp, "chkQuotationPrintCounter") <> "" Then vppQuotationPrintCounter = GetDsValue(dsTemp, "chkQuotationPrintCounter")
                If GetDsValue(dsTemp, "chkSoPrintPreview") <> "" Then vppSoPrintPreview = GetDsValue(dsTemp, "chkSoPrintPreview")

                If GetDsValue(dsTemp, "chkPoShowRecordsWithQtyNotBalance") <> "" Then vppPoShowRecordsWithQtyNotBalance = GetDsValue(dsTemp, "chkPoShowRecordsWithQtyNotBalance")

                If GetDsValue(dsTemp, "chkEditLostFocusNoFreshPricePo") <> "" Then vppEditLostFocusNoFreshPricePo = GetDsValue(dsTemp, "chkEditLostFocusNoFreshPricePo")
                If GetDsValue(dsTemp, "chkEditLostFocusNoFreshPriceQuotation") <> "" Then vppEditLostFocusNoFreshPriceQuotation = GetDsValue(dsTemp, "chkEditLostFocusNoFreshPriceQuotation")
                If GetDsValue(dsTemp, "chkEditLostFocusNoFreshPriceSales") <> "" Then vppEditLostFocusNoFreshPriceSales = GetDsValue(dsTemp, "chkEditLostFocusNoFreshPriceSales")
                If GetDsValue(dsTemp, "chk1stFocusToCustIDSales") <> "" Then vpp1stFocusToCustIDSales = GetDsValue(dsTemp, "chk1stFocusToCustIDSales")
                If GetDsValue(dsTemp, "chkEditLostFocusNoFreshPriceSo") <> "" Then vppEditLostFocusNoFreshPriceSo = GetDsValue(dsTemp, "chkEditLostFocusNoFreshPriceSo")

                If GetDsValue(dsTemp, "chkSoDocumentRevLog") <> "" Then vppSoDocumentRevLog = GetDsValue(dsTemp, "chkSoDocumentRevLog")
                If GetDsValue(dsTemp, "chkSoDocumentRevLog") <> "" Then vppSoDocumentRevLog = GetDsValue(dsTemp, "chkSoDocumentRevLog")
                If GetDsValue(dsTemp, "chkSoCompleteDelAdd") <> "" Then vppPoDocumentRevLog = GetDsValue(dsTemp, "chkSoCompleteDelAdd")
                If GetDsValue(dsTemp, "chkARJobSelIncZero") <> "" Then vppARJobSelIncZero = GetDsValue(dsTemp, "chkARJobSelIncZero")

            End If
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pZAccountModuleSetup> " & ex.Message)
        End Try
    End Sub

    Private Sub pZProjectModuleSetup()
        Try
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select * from m12ProjectSetup")
            If RowCount(dsTemp) > 0 Then

                vppProjectClaimRetenLedger = GetDsValue(dsTemp, "ProjectClaimRetenLedger")
            End If
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pZProjectModuleSetup> " & ex.Message)
        End Try
    End Sub

    Private Sub pGetDefaultDataFromWeb()
        Try
            vppDefaultAddressUrl = ""
            vppIsDefaultAddressFromWeb = False
            Dim vDs07ReceiveFromWeb As New DataSet
            vDs07ReceiveFromWeb = cls00Connection.getDataSet("select * from m07ReceiveFromWeb")
            If RowCount(vDs07ReceiveFromWeb) > 0 Then
                vppDefaultAddressUrl = GetDsValue(vDs07ReceiveFromWeb, "DefaultAddressUrl")
                If GetDsValue(vDs07ReceiveFromWeb, "isDefaultAddressFromWeb") <> "" Then vppIsDefaultAddressFromWeb = GetDsValue(vDs07ReceiveFromWeb, "isDefaultAddressFromWeb")
                vppDefaultVehicleInfoUrl = GetDsValue(vDs07ReceiveFromWeb, "DefaultVehicleInfoUrl")
                If GetDsValue(vDs07ReceiveFromWeb, "DefaultVehicleInfoFromWeb") <> "" Then vppDefaultVehicleInfoFromWeb = GetDsValue(vDs07ReceiveFromWeb, "DefaultVehicleInfoFromWeb")
            End If
            vDs07ReceiveFromWeb.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetDefaultDataFromWeb> " & ex.Message)
        End Try
    End Sub

    Private Sub pGetDashBoardModuleSetup()
        Try
            Dim vDs13DashBoardSetup As New DataSet
            vDs13DashBoardSetup = cls00Connection.getDataSet("select * from m13DashBoardSetup")
            If RowCount(vDs13DashBoardSetup) > 0 Then
                If GetDsValue(vDs13DashBoardSetup, "RefreshInterval") <> "" Then vppRefreshInterval = Val(GetDsValue(vDs13DashBoardSetup, "RefreshInterval"))
                If GetDsValue(vDs13DashBoardSetup, "RecordNoPage") <> "" Then vppRecordNoPage = Val(GetDsValue(vDs13DashBoardSetup, "RecordNoPage"))
            End If
            vDs13DashBoardSetup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetStockModuleSetup> " & ex.Message)
        End Try
    End Sub


    Private Sub pGetStockModuleSetup()
        Try
            Dim vDs14Setup As New DataSet
            vDs14Setup = cls00Connection.getDataSet("select * from m14Setup")
            If RowCount(vDs14Setup) > 0 Then
                If GetDsValue(vDs14Setup, "STCKSaveDetDirectCloseScreen") <> "" Then vppSTCKSaveDetDirectCloseScreen = GetDsValue(vDs14Setup, "STCKSaveDetDirectCloseScreen")
                If GetDsValue(vDs14Setup, "RemainReportSelection") <> "" Then vppStkRemainReportSelectionAfterPrint = GetDsValue(vDs14Setup, "RemainReportSelection")
                If GetDsValue(vDs14Setup, "SHQtyEncode") <> "" Then vppSHQtyEncode = GetDsValue(vDs14Setup, "SHQtyEncode")
                If GetDsValue(vDs14Setup, "SHSalesEncode") <> "" Then vppSHSalesEncode = GetDsValue(vDs14Setup, "SHSalesEncode")
                If GetDsValue(vDs14Setup, "SHCostEncode") <> "" Then vppSHCostEncode = GetDsValue(vDs14Setup, "SHCostEncode")
                If GetDsValue(vDs14Setup, "SHProfitEncode") <> "" Then vppSHProfitEncode = GetDsValue(vDs14Setup, "SHProfitEncode")

                If GetDsValue(vDs14Setup, "SENotShowZPrice") <> "" Then vppSENotShowZPrice = GetDsValue(vDs14Setup, "SENotShowZPrice")
                If GetDsValue(vDs14Setup, "SENotShowZQty") <> "" Then vppSENotShowZQty = GetDsValue(vDs14Setup, "SENotShowZQty")
                If GetDsValue(vDs14Setup, "chkOrderByDateAndDocNo_CustPackingList") <> "" Then vppOrderByDateAndDocNoCustPackingList = GetDsValue(vDs14Setup, "chkOrderByDateAndDocNo_CustPackingList")
                If GetDsValue(vDs14Setup, "chkOrderByDateAndDocNo_SuppPackingList") <> "" Then vppOrderByDateAndDocNoSuppPackingList = GetDsValue(vDs14Setup, "chkOrderByDateAndDocNo_SuppPackingList")

                If GetDsValue(vDs14Setup, "CheckRelatedPartNo") <> "" Then vppCheckRelatedPartNo = GetDsValue(vDs14Setup, "CheckRelatedPartNo")
                If GetDsValue(vDs14Setup, "chkMasterOrderByDateAndDocNo") <> "" Then vppMasterOrderByDateAndDocNo = GetDsValue(vDs14Setup, "chkMasterOrderByDateAndDocNo")
                If GetDsValue(vDs14Setup, "AutoCloseSOAfterGenerateInvoice") <> "" Then vppAutoCloseSOAfterGenerateInvoice = GetDsValue(vDs14Setup, "AutoCloseSOAfterGenerateInvoice")
                If GetDsValue(vDs14Setup, "chkDidNotShowCompleteIncomingDoc") <> "" Then vppDidNotShowCompleteIncomingDoc = GetDsValue(vDs14Setup, "chkDidNotShowCompleteIncomingDoc")
                If GetDsValue(vDs14Setup, "DidNotDefaultPartNoEqualStockID") <> "" Then vppDidNotDefaultPartNoEqualStockID = GetDsValue(vDs14Setup, "DidNotDefaultPartNoEqualStockID")
                If GetDsValue(vDs14Setup, "DidNotDefaultBarcodeEqualStockID") <> "" Then vppDidNotDefaultBarcodeEqualStockID = GetDsValue(vDs14Setup, "DidNotDefaultBarcodeEqualStockID")
                If GetDsValue(vDs14Setup, "ImportVendorPartNoWithLog") <> "" Then vppImportVendorPartNoWithLog = GetDsValue(vDs14Setup, "ImportVendorPartNoWithLog")
                If GetDsValue(vDs14Setup, "chkQtyAccCurrRateFromCurrRateMaster") <> "" Then vppQtyAccCurrRateFromCurrRateMaster = GetDsValue(vDs14Setup, "chkQtyAccCurrRateFromCurrRateMaster")
                If GetDsValue(vDs14Setup, "ViewPictureByWindowDefaultProgram") <> "" Then vppViewPictureByWindowDefaultProgram = GetDsValue(vDs14Setup, "ViewPictureByWindowDefaultProgram")
                If GetDsValue(vDs14Setup, "AutoCallUniqueID") <> "" Then vppAutoCallUniqueID = GetDsValue(vDs14Setup, "AutoCallUniqueID")
                If GetDsValue(vDs14Setup, "AllowDuplicateVenInv") <> "" Then vppAllowDuplicateVenInv = GetDsValue(vDs14Setup, "AllowDuplicateVenInv")
                If GetDsValue(vDs14Setup, "AutoGenerateDetBasedOnIDGIN") <> "" Then vppAutoGenerateDetBasedOnIDGIN = GetDsValue(vDs14Setup, "AutoGenerateDetBasedOnIDGIN")
                If GetDsValue(vDs14Setup, "AutoGenerateDetBasedOnIDGTN") <> "" Then vppAutoGenerateDetBasedOnIDGTN = GetDsValue(vDs14Setup, "AutoGenerateDetBasedOnIDGTN")
                If GetDsValue(vDs14Setup, "DefaultLocationGTN") <> "" Then vppDefaultLocationGTN = GetDsValue(vDs14Setup, "DefaultLocationGTN")

                If GetDsValue(vDs14Setup, "DefaultQtyInPOImport") <> "" Then vppDefaultQtyInPOImport = GetDsValue(vDs14Setup, "DefaultQtyInPOImport")
                If GetDsValue(vDs14Setup, "TempInvoiceEncodePrice") <> "" Then vppTempInvoiceEncodePrice = GetDsValue(vDs14Setup, "TempInvoiceEncodePrice")
                If GetDsValue(vDs14Setup, "RequestPasscodeCreateInvoice") <> "" Then vppRequestPasscodeCreateInvoice = GetDsValue(vDs14Setup, "RequestPasscodeCreateInvoice")
                If GetDsValue(vDs14Setup, "ShowCartonNo") <> "" Then vppShowCartonNo = GetDsValue(vDs14Setup, "ShowCartonNo")
                If GetDsValue(vDs14Setup, "AutoDeductStock") <> "" Then vppAutoDeductStock = GetDsValue(vDs14Setup, "AutoDeductStock")
                If GetDsValue(vDs14Setup, "PromptMinQtyOnHand") <> "" Then vppPromptMinQtyOnHand = GetDsValue(vDs14Setup, "PromptMinQtyOnHand")
                If GetDsValue(vDs14Setup, "STCKLostFocus") <> "" Then vppSTCKLostFocus = GetDsValue(vDs14Setup, "STCKLostFocus")
                If GetDsValue(vDs14Setup, "PartNoEnter") <> "" Then vppPartNoEnter = GetDsValue(vDs14Setup, "PartNoEnter")
                If GetDsValue(vDs14Setup, "DescEnter") <> "" Then vppDescEnter = GetDsValue(vDs14Setup, "DescEnter")
                If GetDsValue(vDs14Setup, "STCKLostFocus_PO") <> "" Then vppSTCKLostFocus_PO = GetDsValue(vDs14Setup, "STCKLostFocus_PO")
                If GetDsValue(vDs14Setup, "PartNoEnter_PO") <> "" Then vppPartNoEnter_PO = GetDsValue(vDs14Setup, "PartNoEnter_PO")
                If GetDsValue(vDs14Setup, "DescEnter_PO") <> "" Then vppDescEnter_PO = GetDsValue(vDs14Setup, "DescEnter_PO")
                If GetDsValue(vDs14Setup, "STCKLostFocus_SO") <> "" Then vppSTCKLostFocus_SO = GetDsValue(vDs14Setup, "STCKLostFocus_SO")
                If GetDsValue(vDs14Setup, "PartNoEnter_SO") <> "" Then vppPartNoEnter_SO = GetDsValue(vDs14Setup, "PartNoEnter_SO")
                If GetDsValue(vDs14Setup, "DescEnter_SO") <> "" Then vppDescEnter_SO = GetDsValue(vDs14Setup, "DescEnter_SO")
                If GetDsValue(vDs14Setup, "STCKLostFocus_Quote") <> "" Then vppSTCKLostFocus_Quote = GetDsValue(vDs14Setup, "STCKLostFocus_Quote")
                If GetDsValue(vDs14Setup, "PartNoEnter_Quote") <> "" Then vppPartNoEnter_Quote = GetDsValue(vDs14Setup, "PartNoEnter_Quote")
                If GetDsValue(vDs14Setup, "DescEnter_Quote") <> "" Then vppDescEnter_Quote = GetDsValue(vDs14Setup, "DescEnter_Quote")
                If GetDsValue(vDs14Setup, "AutoPostInvoiceGenerated") <> "" Then vppAutoPostInvoiceGenerated = GetDsValue(vDs14Setup, "AutoPostInvoiceGenerated")
                If GetDsValue(vDs14Setup, "SyncPoStockID") <> "" Then vppSyncPoStockID = GetDsValue(vDs14Setup, "SyncPoStockID")
                If GetDsValue(vDs14Setup, "SyncSoStockID") <> "" Then vppSyncSoStockID = GetDsValue(vDs14Setup, "SyncSoStockID")
                If GetDsValue(vDs14Setup, "OpenSOonBkOrderExclude") <> "" Then vppOpenSOonBkOrderExclude = GetDsValue(vDs14Setup, "OpenSOonBkOrderExclude")
                If GetDsValue(vDs14Setup, "chkEncodePOPrice") <> "" Then vppEncodePOPrice = GetDsValue(vDs14Setup, "chkEncodePOPrice")

                If GetDsValue(vDs14Setup, "StockSearch") <> "" Then vppStockSearch = GetDsValue(vDs14Setup, "StockSearch")
                If GetDsValue(vDs14Setup, "StockSearchPartNo") <> "" Then vppStockSearchPartNo = GetDsValue(vDs14Setup, "StockSearchPartNo")

                If GetDsValue(vDs14Setup, "HighlightFreeBalance") <> "" Then vppStockHighlightFreeBalance = GetDsValue(vDs14Setup, "HighlightFreeBalance")
                vppStockHighlightFreeBalanceColor = GetDsValue(vDs14Setup, "HighlightFreeBalanceColor")
                If GetDsValue(vDs14Setup, "StockSearchDescription") <> "" Then vppStockSearchDescription = GetDsValue(vDs14Setup, "StockSearchDescription")

                vppPOPriceEncodeStr = GetDsValue(vDs14Setup, "POPriceEncode")
                vppStockClassImageDirectory = GetDsValue(vDs14Setup, "StockClassImageDirectory")

                If GetDsValue(vDs14Setup, "DistPickStck") <> "" Then vppDistPickStck = GetDsValue(vDs14Setup, "DistPickStck")
                If GetDsValue(vDs14Setup, "EncodeGRNPrice") <> "" Then vppEncodeGRNPrice = GetDsValue(vDs14Setup, "EncodeGRNPrice")

                If GetDsValue(vDs14Setup, "DefaultLocation") <> "" Then vppDefaultLocation = GetDsValue(vDs14Setup, "DefaultLocation")
                If GetDsValue(vDs14Setup, "chkOrderByDateAndDocNoGRN") <> "" Then vppOrderByDateAndDocNoGRN = GetDsValue(vDs14Setup, "chkOrderByDateAndDocNoGRN")
                If GetDsValue(vDs14Setup, "chkOrderByDateAndDocNoGIN") <> "" Then vppOrderByDateAndDocNoGIN = GetDsValue(vDs14Setup, "chkOrderByDateAndDocNoGIN")
                If GetDsValue(vDs14Setup, "GINGenExcel") <> "" Then vppGINGenExcel = GetDsValue(vDs14Setup, "GINGenExcel")
                If GetDsValue(vDs14Setup, "chkOrderByDateAndDocNoGTN") <> "" Then vppOrderByDateAndDocNoGTN = GetDsValue(vDs14Setup, "chkOrderByDateAndDocNoGTN")
                If GetDsValue(vDs14Setup, "GTNGenExcel") <> "" Then vppGTNGenExcel = GetDsValue(vDs14Setup, "GTNGenExcel")
                If GetDsValue(vDs14Setup, "SplitSellingPriceBySubCode") <> "" Then vppSplitSellingPriceBySubCode = GetDsValue(vDs14Setup, "SplitSellingPriceBySubCode")
                If GetDsValue(vDs14Setup, "SplitPurchasePriceBySubCode") <> "" Then vppSplitPurchasePriceBySubCode = GetDsValue(vDs14Setup, "SplitPurchasePriceBySubCode")
                If GetDsValue(vDs14Setup, "UpdateSellingPriceToPriceList") <> "" Then vppUpdateSellingPriceToPriceList = GetDsValue(vDs14Setup, "UpdateSellingPriceToPriceList")
                If GetDsValue(vDs14Setup, "UpdatePurchasePriceToPriceList") <> "" Then vppUpdatePurchasePriceToPriceList = GetDsValue(vDs14Setup, "UpdatePurchasePriceToPriceList")
                If GetDsValue(vDs14Setup, "UpdateSellingPriceIncludeSTID") <> "" Then vppUpdateSellingPriceIncludeSTID = GetDsValue(vDs14Setup, "UpdateSellingPriceIncludeSTID")
                If GetDsValue(vDs14Setup, "UpdatePurchasePriceIncludeSTID") <> "" Then vppUpdatePurchasePriceIncludeSTID = GetDsValue(vDs14Setup, "UpdatePurchasePriceIncludeSTID")
                If GetDsValue(vDs14Setup, "UpdateSellingPriceClearValidToDate") <> "" Then vppUpdateSellingPriceClearValidToDate = GetDsValue(vDs14Setup, "UpdateSellingPriceClearValidToDate")
                If GetDsValue(vDs14Setup, "UpdatePurchasePriceClearValidToDate") <> "" Then vppUpdatePurchasePriceClearValidToDate = GetDsValue(vDs14Setup, "UpdatePurchasePriceClearValidToDate")
                If GetDsValue(vDs14Setup, "NoPromptMinOrderPriceWhenNoOnhand") <> "" Then vppNoPromptMinOrderPriceWhenNoOnhand = GetDsValue(vDs14Setup, "NoPromptMinOrderPriceWhenNoOnhand")
                If GetDsValue(vDs14Setup, "ExcludeInvFromIncoming") <> "" Then vppExcludeInvFromIncoming = GetDsValue(vDs14Setup, "ExcludeInvFromIncoming")
                If GetDsValue(vDs14Setup, "ArrangeDeliveryHideCreditNote") <> "" Then vppArrangeDeliveryHideCreditNote = GetDsValue(vDs14Setup, "ArrangeDeliveryHideCreditNote")
                If GetDsValue(vDs14Setup, "ArrangeDeliveryHideSelfCollect") <> "" Then vppArrangeDeliveryHideSelfCollect = GetDsValue(vDs14Setup, "ArrangeDeliveryHideSelfCollect")

                If GetDsValue(vDs14Setup, "DefaultIncludeGIN") <> "" Then vppDefaultIncludeGIN = GetDsValue(vDs14Setup, "DefaultIncludeGIN")
                vppStockMasterPrice = GetDsValue(vDs14Setup, "StockMasterPrice")

                vppDocWidthGRN = Val(GetDsValue(vDs14Setup, "DocWidthGRN"))
                vppDocWidthGIN = Val(GetDsValue(vDs14Setup, "DocWidthGIN"))
                vppDocWidthGTN = Val(GetDsValue(vDs14Setup, "DocWidthGTN"))

                vppStockSellingPriceSeq = GetDsValue(vDs14Setup, "StockSellingPriceSeq")
                vppQuotationSTCKSPSeq = GetDsValue(vDs14Setup, "QuotationSTCKSPSeq")
                vppQuotationSTIDSPSeq = GetDsValue(vDs14Setup, "QuotationSTIDSPSeq")
                vppSOSTCKSPSeq = GetDsValue(vDs14Setup, "SOSTCKSPSeq")
                vppSOSTIDSPSeq = GetDsValue(vDs14Setup, "SOSTIDSPSeq")
                vppARINSTCKSPSeq = GetDsValue(vDs14Setup, "ARINSTCKSPSeq")
                vppARINSTIDSPSeq = GetDsValue(vDs14Setup, "ARINSTIDSPSeq")

                vppPOSTCKPPSeq = GetDsValue(vDs14Setup, "POSTCKPPSeq")
                vppPOSTIDPPSeq = GetDsValue(vDs14Setup, "POSTIDPPSeq")
                vppPayableSTCKPPSeq = GetDsValue(vDs14Setup, "PayableSTCKPPSeq")
                vppPayableSTIDPPSeq = GetDsValue(vDs14Setup, "PayableSTIDPPSeq")

                vppMinPurchasePrice = Val(GetDsValue(vDs14Setup, "MinPurchasePrice"))
                vppMaxPurchasePrice = Val(GetDsValue(vDs14Setup, "MaxPurchasePrice"))
                vppMinSellingPrice = Val(GetDsValue(vDs14Setup, "MinSellingPrice"))
                vppMaxSellingPrice = Val(GetDsValue(vDs14Setup, "MaxSellingPrice"))
                If GetDsValue(vDs14Setup, "importexcel") <> "" Then vppIncomingImportExcel = GetDsValue(vDs14Setup, "importexcel")
                If GetDsValue(vDs14Setup, "PostToWebYN") <> "" Then vppPostToWebYN = GetDsValue(vDs14Setup, "PostToWebYN")
                If GetDsValue(vDs14Setup, "NotShowOnhand0") <> "" Then vppNotShowOnhand0 = GetDsValue(vDs14Setup, "NotShowOnhand0")
                vppCostDef = GetDsValue(vDs14Setup, "CostDef")
                vppPrinterName = GetDsValue(vDs14Setup, "PrinterName")
                vppPaperSize = GetDsValue(vDs14Setup, "PaperSize")
            End If
            vDs14Setup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetStockModuleSetup> " & ex.Message)
        End Try
    End Sub

    Private Sub pGetCashFlowSettings()
        Dim dsTemp As New DataSet
        Try
            dsTemp = cls00Connection.getDataSet("select * from m02CashFlowSetup ")
            If RowCount(dsTemp) > 0 Then

                If GetDsValue(dsTemp, "IncludeSalesInv") <> "" Then vppCFIncludeSalesInv = GetDsValue(dsTemp, "IncludeSalesInv")
                vppCFIncludeSalesInvType = GetDsValue(dsTemp, "IncludeSalesInvType")
                vppCFBufferSalesInvDays = Val(GetDsValue(dsTemp, "BufferSalesInvDays"))
                vppCFBufferPayableInvDays = Val(GetDsValue(dsTemp, "BufferPayableInvDays"))
                If GetDsValue(dsTemp, "IncludeHPAgency") <> "" Then vppCFIncludeHPAgency = GetDsValue(dsTemp, "IncludeHPAgency")
                If GetDsValue(dsTemp, "FinanceLoanDisb") <> "" Then vppCFFinanceLoanDisb = GetDsValue(dsTemp, "FinanceLoanDisb")
                If GetDsValue(dsTemp, "DealerLoanDisb") <> "" Then vppCFDealerLoanDisb = GetDsValue(dsTemp, "DealerLoanDisb")
                If GetDsValue(dsTemp, "DealerTopUp") <> "" Then vppCFDealerTopUp = GetDsValue(dsTemp, "DealerTopUp")
            End If
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetCashFlowSettings> " & ex.Message)
        Finally
            dsTemp.Dispose()
        End Try
    End Sub
    Private Sub pGetHRMasterSetup()
        Dim dsTemp As New DataSet
        Try
            dsTemp = cls00Connection.getDataSet("select * from m17Setup ")
            If RowCount(dsTemp) > 0 Then
                If GetDsValue(dsTemp, "HRLeaveApplication") <> "" Then vppHRLeaveApplication = GetDsValue(dsTemp, "HRLeaveApplication")
                If GetDsValue(dsTemp, "chkEApprovalByClaimDetail") <> "" Then vppHREApprovalByClaimDetail = GetDsValue(dsTemp, "chkEApprovalByClaimDetail")
                If GetDsValue(dsTemp, "DefaultRecords") <> "" Then vppDefaultRecords = GetDsValue(dsTemp, "DefaultRecords")
                If GetDsValue(dsTemp, "LimitBalanceLeaveBringForward") <> "" Then vppLimitBalanceLeaveBringForward = GetDsValue(dsTemp, "LimitBalanceLeaveBringForward")
            End If
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetHRMasterSetup> " & ex.Message)
        Finally
            dsTemp.Dispose()
        End Try
    End Sub
    Private Sub pGetZServiceMasterSetup()
        Try
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select * from m24ServiceRecordMasterSetup")
            If RowCount(dsTemp) > 0 Then
                If GetDsValue(dsTemp, "WebToZsoftSubmitStatus") <> "" Then vppWebToZsoftSubmitStatus = GetDsValue(dsTemp, "WebToZsoftSubmitStatus")
                If GetDsValue(dsTemp, "WebToZsoftFileStatus") <> "" Then vppWebToZsoftFileStatus = GetDsValue(dsTemp, "WebToZsoftFileStatus")
                If GetDsValue(dsTemp, "WebToZsoftStatus") <> "" Then vppWebToZsoftStatus = GetDsValue(dsTemp, "WebToZsoftStatus")
                If GetDsValue(dsTemp, "WebToZsoftDetStatus") <> "" Then vppWebToZsoftDetStatus = GetDsValue(dsTemp, "WebToZsoftDetStatus")
                If GetDsValue(dsTemp, "WebToZsoftGeneratePDF") <> "" Then vppWebToZsoftGeneratePDF = GetDsValue(dsTemp, "WebToZsoftGeneratePDF")
                If GetDsValue(dsTemp, "QuickServiceFileStatus") <> "" Then vppQuickServiceFileStatus = GetDsValue(dsTemp, "QuickServiceFileStatus")
                If GetDsValue(dsTemp, "QuickServiceGeneratePDF") <> "" Then vppQuickServiceGeneratePDF = GetDsValue(dsTemp, "QuickServiceGeneratePDF")
                If GetDsValue(dsTemp, "QuickServiceSubmitStatus") <> "" Then vppQuickServiceSubmitStatus = GetDsValue(dsTemp, "QuickServiceSubmitStatus")
                If GetDsValue(dsTemp, "EApprovalAutoUpdateSR") <> "" Then vppEApprovalAutoUpdateSR = GetDsValue(dsTemp, "EApprovalAutoUpdateSR")
                If GetDsValue(dsTemp, "NotAllowSaveIfDetStIsO") <> "" Then vppNotAllowSaveIfDetStIsO = GetDsValue(dsTemp, "NotAllowSaveIfDetStIsO")
                If GetDsValue(dsTemp, "chkCalTotalDurationByTimeInOut") <> "" Then vppCalTotalDurationByTimeInOut = GetDsValue(dsTemp, "chkCalTotalDurationByTimeInOut")
                If GetDsValue(dsTemp, "AutoEmailCheckAttempts") <> "" Then vppAutoEmailCheckAttempts = GetDsValue(dsTemp, "AutoEmailCheckAttempts")
                If GetDsValue(dsTemp, "AutoUpdateClientDetailsServiceContract") <> "" Then vppAutoUpdateClientDetailsServiceContract = GetDsValue(dsTemp, "AutoUpdateClientDetailsServiceContract")

                If GetDsValue(dsTemp, "DisableDeleteSR") <> "" Then vppDisableDeleteSR = GetDsValue(dsTemp, "DisableDeleteSR")
                If GetDsValue(dsTemp, "DisableDeleteSC") <> "" Then vppDisableDeleteSC = GetDsValue(dsTemp, "DisableDeleteSC")

                If GetDsValue(dsTemp, "ShowSROnScreenLoad") <> "" Then vppShowSROnScreenLoad = GetDsValue(dsTemp, "ShowSROnScreenLoad")
                If GetDsValue(dsTemp, "ShowSCOnScreenLoad") <> "" Then vppShowSCOnScreenLoad = GetDsValue(dsTemp, "ShowSCOnScreenLoad")
                If GetDsValue(dsTemp, "RFScheduleType") <> "" Then vppRFScheduleType = GetDsValue(dsTemp, "RFScheduleType")


                If GetDsValue(dsTemp, "JobOrderAssignment") <> "" Then vppJobOrderAssignment = GetDsValue(dsTemp, "JobOrderAssignment")
                If GetDsValue(dsTemp, "ScheduleSVAfterUpdateContr") <> "" Then vppScheduleSVAfterUpdateContract = GetDsValue(dsTemp, "ScheduleSVAfterUpdateContr")
                If GetDsValue(dsTemp, "ConfirmForServiceAddressEButton") <> "" Then vppConfirmForServiceAddressEButton = GetDsValue(dsTemp, "ConfirmForServiceAddressEButton")
                If GetDsValue(dsTemp, "ServerNo") <> "" Then vppServerNoRequired = GetDsValue(dsTemp, "ServerNo")
                If GetDsValue(dsTemp, "CompanyNo") <> "" Then vppCompanyNoRequired = GetDsValue(dsTemp, "CompanyNo")
                If GetDsValue(dsTemp, "ContractGrpRequired") <> "" Then vppContractGrpRequired = GetDsValue(dsTemp, "ContractGrpRequired")
                If GetDsValue(dsTemp, "SalesManRequired") <> "" Then vppSalesManRequired = GetDsValue(dsTemp, "SalesManRequired")
                If GetDsValue(dsTemp, "ServiceReqContractNo") <> "" Then vppServiceReqContractNo = GetDsValue(dsTemp, "ServiceReqContractNo")
                If GetDsValue(dsTemp, "ServiceReqServiceIDDet") <> "" Then vppServiceReqServiceIDDet = GetDsValue(dsTemp, "ServiceReqServiceIDDet")

                If GetDsValue(dsTemp, "AllowedToCloseUnbillJob") <> "" Then vppAllowedToCloseUnbillJob = GetDsValue(dsTemp, "AllowedToCloseUnbillJob")
                If GetDsValue(dsTemp, "CloseJobOrderOnApprovalCompleteScrRecord") <> "" Then vppCloseJobOrderOnApprovalCompleteScrRecord = GetDsValue(dsTemp, "CloseJobOrderOnApprovalCompleteScrRecord")
                If GetDsValue(dsTemp, "ExcludeToBillAnd0Amount") <> "" Then vppExcludeToBillAnd0Amount = GetDsValue(dsTemp, "ExcludeToBillAnd0Amount")
                If GetDsValue(dsTemp, "IncOurRefYourRef") <> "" Then vppIncOurRefYourRef = GetDsValue(dsTemp, "IncOurRefYourRef")
                vppUploadDayLimit = Val(GetDsValue(dsTemp, "UploadDayLimit"))

                vppPrinterNameJobOrder = GetDsValue(dsTemp, "PrinterNameJobOrder")
                vppSRPastRecordNumber = Val(GetDsValue(dsTemp, "PastRecordNumber"))
                vppSRAutoAssignInterval = Val(GetDsValue(dsTemp, "AutoAssignInterval"))
                vppSRAutoAssignDuration = Val(GetDsValue(dsTemp, "AutoAssignDuration"))
                vppAutoEmailAttemptsLimit = Val(GetDsValue(dsTemp, "AutoEmailAttemptsLimit"))
                vppSRAutoAssignStart = GetDsValue(dsTemp, "AutoAssignStart")
                vppSRAutoAssignEnd = GetDsValue(dsTemp, "AutoAssignEnd")


                vppAllocationMethod = GetDsValue(dsTemp, "AllocationMethod")
                vppSROrder = GetDsValue(dsTemp, "SROrder")
                vppScheduleAutoAssignBy = GetDsValue(dsTemp, "ScheduleAutoAssignBy")

                vppJobMaxRecord = IIf(Val(GetDsValue(dsTemp, "JobOrderMaxRec")) <> 0, Val(GetDsValue(dsTemp, "JobOrderMaxRec")), 999999)
                vppSRMaxRecord = IIf(Val(GetDsValue(dsTemp, "ServiceRecordMaxRec")) <> 0, Val(GetDsValue(dsTemp, "ServiceRecordMaxRec")), 999999)
                vppContractMaxRecord = IIf(Val(GetDsValue(dsTemp, "ServiceContractMaxRec")) <> 0, Val(GetDsValue(dsTemp, "ServiceContractMaxRec")), 999999)

                vppRecordPeriodJob = GetDsValue(dsTemp, "RecordPeriodJob")
                If cls00Regional.Period_Valid(vppRecordPeriodJob, False) = False Then
                    vppRecordPeriodJob = cls00Regional.Period_SetNow
                End If

                vppRecordPeriodService = GetDsValue(dsTemp, "RecordPeriodService")
                If cls00Regional.Period_Valid(vppRecordPeriodService, False) = False Then
                    vppRecordPeriodService = cls00Regional.Period_SetNow
                End If

                vppRecordPeriodContract = GetDsValue(dsTemp, "RecordPeriodContract")
                If cls00Regional.Period_Valid(vppRecordPeriodContract, False) = False Then
                    vppRecordPeriodContract = cls00Regional.Period_SetNow
                End If

            End If
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetZServiceMasterSetup> " & ex.Message)
        End Try
    End Sub
    Private Sub pGetWorkShopSetup()
        Try
            Dim vDs19Setup As New DataSet
            vDs19Setup = cls00Connection.getDataSet("select * from m19Setup")
            If RowCount(vDs19Setup) > 0 Then
                If GetDsValue(vDs19Setup, "CalculateTotalPrice").ToLower = "byunitprice" Then vppWorkShopCalculateTotalPrice = "ByUnitPrice"
                vppWorkShopPaperSize = GetDsValue(vDs19Setup, "PaperSize")
                If GetDsValue(vDs19Setup, "PrintNoPreview") <> "" Then
                    vppWorkShopPrintNoPreview = GetDsValue(vDs19Setup, "PrintNoPreview")
                End If
                If GetDsValue(vDs19Setup, "NoNeedCheckIn") <> "" Then
                    vppWorkShopNoNeedCheckIn = GetDsValue(vDs19Setup, "NoNeedCheckIn")
                End If

                vppWorkShopVehicleSelection = GetDsValue(vDs19Setup, "VehicleSelection")
                vppWorkOrderPriceLevelSequence = GetDsValue(vDs19Setup, "WorkOrderPriceLevelSequence")
                vppUseWorkshopBrandModelScreen = IIf(GetDsValue(vDs19Setup, "UseWorkshopBrandModelScreen") = "", False, GetDsValue(vDs19Setup, "UseWorkshopBrandModelScreen"))
            End If
            vDs19Setup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetWorkShopSetup> " & ex.Message)
        End Try
    End Sub
    Public Function Parameter_Retrieve_Single(ByVal pName As String) As String
        Parameter_Retrieve_Single = ""
        Try
            Dim vRecordset As New DataSet
            vRecordset = cls00Connection.getDataSet("SELECT Value FROM m07Parameter WHERE Name = '" & cls00Regional.String_Filter(pName) & "' ")

            If RowCount(vRecordset) <= 0 Then
                Parameter_Retrieve_Single = ""
            Else
                Parameter_Retrieve_Single = GetDsValue(vRecordset, "Value")
            End If
            vRecordset.Clear()
            vRecordset.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0

        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",prefix) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 8) & "')"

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

    '[kexing 20140805] ST201408-029
    Private Sub pGetClinicModuleSetup()
        Try
            Dim vDs26Setup As New DataSet
            vDs26Setup = cls00Connection.getDataSet("select * from m26Setup")
            If RowCount(vDs26Setup) > 0 Then
                vppClinicPrinterName = GetDsValue(vDs26Setup, "PrinterName")
                vppClinicPaperSize = GetDsValue(vDs26Setup, "PageSize")
                vppClinicPrintPreview = GetDsValue(vDs26Setup, "PrintPreview")
                vppClinicPathConsentAcupunctureTreatment = GetDsValue(vDs26Setup, "PathConsentAcupunctureTreatment")
                If GetDsValue(vDs26Setup, "chkConsultation") <> "" Then vppchkConsultation = GetDsValue(vDs26Setup, "chkConsultation")
                If GetDsValue(vDs26Setup, "chkTreatment") <> "" Then vppchkTreatment = GetDsValue(vDs26Setup, "chkTreatment")
                If GetDsValue(vDs26Setup, "chkMedication") <> "" Then vppchkMedication = GetDsValue(vDs26Setup, "chkMedication")
                If GetDsValue(vDs26Setup, "chkOthers") <> "" Then vppchkOthers = GetDsValue(vDs26Setup, "chkOthers")
            End If
            vDs26Setup.Dispose()
        Catch ex As Exception
            MsgBox("<z07Parameter.pGetClinicModuleSetup> " & ex.Message)
        End Try
    End Sub

End Class
