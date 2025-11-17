Imports System.Data.SqlClient
Imports System.Windows.Forms

Public Class z09Asset
    Public Function m09AssetCode_Exist(ByVal pAssetCode As String) As Boolean
        Try
            Dim vSql As String
            Dim vpDs09AssetSel As New DataSet
            vSql = "SELECT * FROM m09Asset WHERE LTRIM(RTRIM(AssetCode)) = '" & cls00Regional.String_Filter(pAssetCode) & "'"
            vpDs09AssetSel = cls00Connection.getDataSet(vSql, vpConnStr)
            If vpDs09AssetSel.Tables(0).Rows.Count <= 0 Then
                m09AssetCode_Exist = False
            Else
                m09AssetCode_Exist = True
            End If
            vpDs09AssetSel.Clear()
            vpDs09AssetSel.Dispose()
        Catch ex As Exception
            MsgBox("<z09Asset.m09AssetCode_Exist> " & ex.Message)
            m09AssetCode_Exist = False
        End Try
    End Function

    Public Function m09AssetNo_Exist(ByVal pAssetNo As String) As Boolean
        Try
            Dim vSql As String

            Dim vpDs09AssetSel As New DataSet

            vSql = "SELECT * FROM m09Asset WHERE AssetNo = '" & cls00Regional.String_Filter(pAssetNo) & "'"
            vpDs09AssetSel = cls00Connection.getDataSet(vSql, vpConnStr)

            If vpDs09AssetSel.Tables(0).Rows.Count <= 0 Then
                m09AssetNo_Exist = False
                vpSearchItem1 = ""
            Else
                m09AssetNo_Exist = True
                vpSearchItem1 = cls00Regional.Nothing_toString(vpDs09AssetSel.Tables(0).Rows(0)!AssetRegNo)
            End If
            vpDs09AssetSel.Clear()
            vpDs09AssetSel.Dispose()
        Catch ex As Exception
            MsgBox("<z09Asset.m09AssetCode_Exist> " & ex.Message)
            m09AssetNo_Exist = False
        End Try
    End Function

    Public Function m09AssetRegNo_Exist(ByVal pAssetRegNo As String) As Boolean
        Try
            Dim vSql As String

            Dim vpDs09AssetSel As New DataSet

            vSql = "SELECT * FROM m09Asset WHERE AssetRegNo = '" & cls00Regional.String_Filter(pAssetRegNo) & "'"
            vpDs09AssetSel = cls00Connection.getDataSet(vSql, vpConnStr)

            If vpDs09AssetSel.Tables(0).Rows.Count <= 0 Then
                m09AssetRegNo_Exist = False
                vpSearchItem1 = ""
            Else
                m09AssetRegNo_Exist = True
                vpSearchItem1 = cls00Regional.Nothing_toString(vpDs09AssetSel.Tables(0).Rows(0)!AssetRegNo)
            End If
            vpDs09AssetSel.Clear()
            vpDs09AssetSel.Dispose()
        Catch ex As Exception
            MsgBox("<z09Asset.m09AssetRegNo_Exist> " & ex.Message)
            m09AssetRegNo_Exist = False
        End Try
    End Function

    Public Function m09Asset_AssetRegNo_ByInCharge(ByVal pInChargeID As String) As String
        Try
            Dim vSql As String
            Dim vDsTemp As New DataSet
            vSql = "SELECT AssetRegNo FROM m09Asset WHERE InChargeID = '" & cls00Regional.String_Filter(pInChargeID) & "'"
            vDsTemp = cls00Connection.getDataSet(vSql, vpConnStr)
            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m09Asset_AssetRegNo_ByInCharge = ""
            Else
                m09Asset_AssetRegNo_ByInCharge = cls00Regional.Nothing_toString(vDsTemp.Tables(0).Rows(0)!AssetRegNo)
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z09Asset.m09AssetCode_Exist> " & ex.Message)
            m09Asset_AssetRegNo_ByInCharge = ""
        End Try
    End Function

    Public Sub m09AssetValRevision_Update()
        Try
            Dim vDsTemp As New DataSet, LSsql As String
            LSsql = "SELECT * FROM m09AssetValRevision WHERE Status = 'O' " _
             & "AND EffectiveDate <= CONVERT(DATETIME, '" & Now & "', 103) "
            vDsTemp = cls00Connection.getDataSet(LSsql)

            If RowCount(vDsTemp) > 0 Then
                For i = 0 To RowCount(vDsTemp) - 1
                    If m09AssetValRevision_UpdateYN(GetDsValue(vDsTemp, "AssetID", i), GetDsValue(vDsTemp, "AssetCode", i), GetDsValue(vDsTemp, "EffectiveDate", i)) = True Then
                        Dim EffectiveDate As String = IIf(IsDate(GetDsValue(vDsTemp, "EffectiveDate", i)), " convert(datetime,'" & GetDsValue(vDsTemp, "EffectiveDate", i) & "',103)", " null ")
                        LSsql = "UPDATE m09Asset SET MarketValue = " & Val(GetDsValue(vDsTemp, "MarketValue", i)) & ", " _
                              & "MarketCost = " & Val(GetDsValue(vDsTemp, "MarketCost", i)) & ", Value = " & Val(GetDsValue(vDsTemp, "Value", i)) & ", " _
                              & "ValueDate = " & EffectiveDate & ", " _
                              & "CostDate = " & EffectiveDate & " " _
                              & "WHERE AssetNo = '" & cls00Regional.String_Filter(GetDsValue(vDsTemp, "AssetID", i)) & "' " _
                              & "AND AssetCode = '" & cls00Regional.String_Filter(GetDsValue(vDsTemp, "AssetCode", i)) & "' "
                        cls00Connection.UpdateData(LSsql)
                        cls00Connection.UpdateData("update m09AssetValRevision set Status='P' where code=" & GetDsValue(vDsTemp, "code", i) & "")
                    End If
                Next i
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z09Asset.m09AssetValRevision_Update> " & ex.Message)
        End Try
    End Sub

    Public Function m09AssetValRevision_UpdateYN(ByVal pAssetID As String, ByVal pAssetCode As String, ByVal pEffectiveDate As Date) As Boolean
        m09AssetValRevision_UpdateYN = True
        Try
            Dim vRsTemp As New DataSet, LSsql As String
            LSsql = "SELECT TOP 1 * FROM m09AssetValRevision WHERE AssetID = '" & pAssetID & "' " _
                  & "AND AssetCode = '" & pAssetCode & "' AND Status = 'P' " _
                  & "ORDER BY EffectiveDate DESC, Code DESC "
            vRsTemp = cls00Connection.getDataSet(LSsql)
            If RowCount(vRsTemp) > 0 And IsDate(pEffectiveDate) And IsDate(GetDsValue(vRsTemp, "EffectiveDate")) Then
                If CDate(pEffectiveDate) < CDate(GetDsValue(vRsTemp, "EffectiveDate")) Then
                    m09AssetValRevision_UpdateYN = False
                End If
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z09Asset.m09AssetValRevision_UpdateYN> " & ex.Message)
        End Try
    End Function

    Public Function m09Asset_GetAssetGrp(ByVal pAssetNo As String) As String
        m09Asset_GetAssetGrp = ""
        If pAssetNo = "" Then Exit Function
        Try
            Dim vSql As String
            Dim vDsTemp As New DataSet
            vSql = "SELECT AssetGrp FROM m09Asset WHERE AssetNo = '" & cls00Regional.String_Filter(pAssetNo) & "'"
            vDsTemp = cls00Connection.getDataSet(vSql, vpConnStr)
            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m09Asset_GetAssetGrp = ""
            Else
                m09Asset_GetAssetGrp = GetDsValue(vDsTemp, "AssetGrp")
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z09Asset.m09Asset_GetAssetGrp> " & ex.Message)
            m09Asset_GetAssetGrp = "" = ""
        End Try
    End Function

    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String, ByVal pModule As String) As Integer
        InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = ""

            Select Case UCase(pModule)
                Case "ASSET BRAND"
                    strInsert = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Brand) " _
                        & "VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','SYS-GEN')"
                Case Else
                    strInsert = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ") " _
                        & "VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ')"
            End Select

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z09Asset.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function m09Asset_Get_LedgerGrp(pAssetCode As String, pFieldName As String) As String
        m09Asset_Get_LedgerGrp = ""
        Dim vRsTemp As DataSet, LSsql As String
        LSsql = "SELECT " & pFieldName & " FROM m09Asset WHERE AssetCode = '" & pAssetCode & "' "
        vRsTemp = cls00Connection.getDataSet(LSsql)
        If RowCount(vRsTemp) > 0 Then
            m09Asset_Get_LedgerGrp = GetDsValue(vRsTemp, "pFieldName")
        End If
        vRsTemp.Clear()
        vRsTemp.Dispose()
    End Function

    Public Function m09AssetGrp_Desc1(ByVal pAssetGrp As String) As String
        m09AssetGrp_Desc1 = ""
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT Desc1 FROM m09AssetGrp WHERE AssetGrp = '" & cls00Regional.String_Filter(pAssetGrp) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql)

            If RowCount(vRsTemp) > 1 Then
                m09AssetGrp_Desc1 = ""
            Else
                m09AssetGrp_Desc1 = GetDsValue(vRsTemp, "Desc1") & ""
            End If

            vRsTemp.Clear() : vRsTemp = Nothing

        Catch ex As Exception
            MsgBox("<z09Asset.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Sub Update_m09Asset(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal pSource As String, ByVal pIndex As Integer)
        Try
            If pAction = "U" Then
                If pSource <> "APIN" Then '[chengwenkai]ST1002-16 1207 220210
                    cls00Connection.UpdateData("UPDATE m09asset SET Status = 'S' " _
                         & "WHERE Assetcode ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", pIndex)) & "'")
                End If

                Dim strSql As String = ""
                If pSource = "APIN" Then '[chengwenkai]ST1002-16 1207 220210
                    strSql = "update m09asset SET PurfmCcode ='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "CustCode")) & "',PurfmCName ='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "CustName")) & "'," &
                                 " PurchVal  ='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ValueBase")) & "',PurchOVal   ='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ValueOriginal")) & "',PurchRef ='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "',PurchBy ='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "staffid")) & "',purchdt =Convert(DateTime,'" & IIf(IsDate(GetDsValue(pDsHeader, "SalesDate")), GetDsValue(pDsHeader, "SalesDate"), "") & "', 103) ," &
                                 " PurchCurr ='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "Currency")) & "', PurchExRate ='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ExchangeRate")) & "',PurfmInvNo ='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ReferenceYour")) & "'" &
                                 " where Assetcode ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, pIndex)) & "'"
                Else
                    strSql = "update m09asset SET SoldToCoID='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "CustCode")) & "',SoldToCoName='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "CustName")) & "'," &
                                 " SoldVal='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ValueBase")) & "',SoldRef='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "VoucherNumber")) & "',SoldBy='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "SupportCode")) & "',SoldDate=Convert(DateTime,'" & IIf(IsDate(GetDsValue(pDsHeader, "SalesDate")), GetDsValue(pDsHeader, "SalesDate"), "") & "', 103) " &
                                 "where Assetcode ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", pIndex)) & "'"
                End If
                cls00Connection.UpdateData(strSql)
            Else
                '[/chengwenkai]ST1003-08 1653 060310
                cls00Connection.UpdateData("UPDATE m09asset SET Status = 'O',SoldToCoID='',SoldToCoName='',SoldVal='0',SoldRef='',SoldDate=null,SoldBy=''  " _
                      & "WHERE Assetcode ='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", pIndex)) & "'")
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m09AssetAccountInfo_UpdateARIN(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal pSource As String, ByVal pIndex As Integer)
        Try
            If pAction = "U" Then
                Dim strSql = "Select 1 from m09AssetAccountInfo m09AssetAccountInfo inner join m09Asset m09Asset on m09Asset.AssetNo = m09AssetAccountInfo.AssetID where m09Asset.AssetCode = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", pIndex)) & "'"
                Dim dsTmp = cls00Connection.getDataSet(strSql)
                If RowCount(dsTmp) > 0 Then
                    strSql = "Update m09AssetAccountInfo set SoldToType='" & GetDsValue(pDsHeader, "ContactType") & "', " &
                        " SoldToCustCode='" & GetDsValue(pDsHeader, "CustCode") & "', " &
                        " SoldToCustName ='" & GetDsValue(pDsHeader, "CustName") & "', " &
                        " SoldRef='" & GetDsValue(pDsHeader, "VoucherNumber") & "', " &
                        " SoldValue=" & GetDsValue(pDsDetail, "ValueBase", pIndex) & ", " &
                        " SoldDate=convert(date,'" & GetDsValue(pDsHeader, "SalesDate") & "',103) from m09AssetAccountInfo m09AssetAccountInfo inner join m09Asset m09Asset on m09Asset.AssetNo = m09AssetAccountInfo.AssetID where m09Asset.AssetCode = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", pIndex)) & "'"
                    cls00Connection.UpdateData(strSql)
                End If
            Else
                Dim strSql = "Update m09AssetAccountInfo set SoldToType='', " &
                        " SoldToCustCode='', " &
                        " SoldToCustName ='', " &
                        " SoldRef='', " &
                        " SoldValue=0, " &
                        " SoldDate=NULL from m09AssetAccountInfo m09AssetAccountInfo inner join m09Asset m09Asset on m09Asset.AssetNo = m09AssetAccountInfo.AssetID where m09Asset.AssetCode = '" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", pIndex)) & "'"
                cls00Connection.UpdateData(strSql)
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Friend Function m09AssetAccountInfo_UpdateAPIN(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal pIndex As Integer) As Boolean
        m09AssetAccountInfo_UpdateAPIN = False
        Try
            Select Case pAction.ToUpper()
                Case "U"
                    Dim strSql As String = "SELECT TOP 1 * FROM m09AssetAccountInfo WHERE AssetID = " &
               " (SELECT AssetNo FROM m09Asset WHERE AssetCode = '" & GetDsValue(pDsDetail, "RefType", pIndex) & "');"
                    Dim ds As DataSet = cls00Connection.getDataSet(strSql)

                    Dim strSqlUpdate As String = ""

                    If RowCount(ds) > 0 Then
                        strSqlUpdate = "UPDATE m09AssetAccountInfo SET PurchaseFromType = D.ContactType, PurchaseFromCustCode = D.CustCode, " &
                            " PurchaseFromCustName = D.CustName, PurchaseRef = D.VoucherNumber, " &
                            " PurchaseCost = isNUll(PurchaseCost,0) + C.ValueBase, PurchaseDate =  D.SalesDate , PurCalendarPeriod =  D.CalendarPeriod, " &
                            " LastAddEditStaff = '" & vpStaffId & "', LastAddEditDate = GETDATE() " &
                            " FROM m09AssetAccountInfo A JOIN m09Asset B ON (A.AssetID = B.AssetNo) " &
                            " JOIN m02PayableDet C ON (B.AssetCode = C.RefType) " &
                            " JOIN m02Payable D ON (C.VoucherNumber = D.VoucherNumber) " &
                            " WHERE B.AssetCode = '" & GetDsValue(pDsDetail, "RefType", pIndex) & "' " &
                            " AND D.VoucherNumber='" & GetDsValue(pDsHeader, "VoucherNumber") & "' " &
                            " And C.CODE = " & GetDsValue(pDsDetail, "CODE", pIndex) & " ;"
                    Else
                        Dim code As Integer = cls00Common.InitSqlCode("m09AssetAccountInfo", "AssetID", "Entrystaff", vpStaffId, vpConnStr)

                        Dim dsAsset As DataSet = cls00Connection.getDataSet("SELECT A.AssetNo, A.AssetCode, A.AssetRegNo, A.purchdt, " &
                                                                            " B.SalesLedgerCode, B.SalesSubLedgerCode, B.PurchaseLedgerCode, B.PurchaseSubLedgerCode, " &
                                                                            " B.DeprExpLedgerCode, B.DeprExpSubLedgerCode, B.AccDeprLedgerCode, B.AccDeprSubLedgerCode " &
                                                                            " FROM m09Asset A LEFT OUTER JOIN m09AssetGrp B ON A.AssetGrp = B.AssetGrp WHERE A.AssetCode = '" & GetDsValue(pDsDetail, "RefType", pIndex) & "';")

                        Dim LedgercodeSales As String = ""
                        Dim LedgercodePurchase As String = ""
                        Dim LedgercodeDeprExpenses As String = ""
                        Dim AccDeprLedgerCode As String = ""

                        Dim SubLedgercodeSales As String = ""
                        Dim SubLedgercodePurchase As String = ""
                        Dim SubLedgercodeDeprExpenses As String = ""
                        Dim AccDeprSubLedgerCode As String = ""

                        If RowCount(dsAsset) > 0 Then
                            If GetDsValue(dsAsset, "SalesLedgerCode").Trim <> "" Then
                                LedgercodeSales = GetDsValue(dsAsset, "SalesLedgerCode")
                                SubLedgercodeSales = GetDsValue(dsAsset, "SalesSubLedgerCode")
                            Else
                                LedgercodeSales = vppLedgerZAssetSales
                                SubLedgercodeSales = vppSubLedgerZAssetSales
                            End If
                            If GetDsValue(dsAsset, "PurchaseLedgerCode").Trim <> "" Then
                                LedgercodePurchase = GetDsValue(dsAsset, "PurchaseLedgerCode")
                                SubLedgercodePurchase = GetDsValue(dsAsset, "PurchaseSubLedgerCode")
                            Else
                                LedgercodePurchase = vppLedgerZAssetPurchase
                                SubLedgercodePurchase = vppSubLedgerZAssetPurchase
                            End If
                            If GetDsValue(dsAsset, "DeprExpLedgerCode").Trim <> "" Then
                                LedgercodeDeprExpenses = GetDsValue(dsAsset, "DeprExpLedgerCode")
                                SubLedgercodeDeprExpenses = GetDsValue(dsAsset, "DeprExpSubLedgerCode")
                            Else
                                LedgercodeDeprExpenses = vppLedgerZAssetDeprExp
                                SubLedgercodeDeprExpenses = vppSubLedgerZAssetDeprExp
                            End If
                            If GetDsValue(dsAsset, "AccDeprLedgerCode").Trim <> "" Then
                                AccDeprLedgerCode = GetDsValue(dsAsset, "AccDeprLedgerCode")
                                AccDeprSubLedgerCode = GetDsValue(dsAsset, "AccDeprSubLedgerCode")
                            Else
                                AccDeprLedgerCode = vppLedgerZAssetAccDepr
                                AccDeprSubLedgerCode = vppSubLedgerZAssetAccDepr
                            End If
                        End If

                        Dim DeprEnd As String = "NULL"

                        If GetDsValue(dsAsset, "purchdt").Length > 0 Then
                            Dim tmp As String = GetDsValue(dsAsset, "purchdt")

                            If IsDate(tmp) Then
                                Dim LSpurchDt1stDay As String
                                LSpurchDt1stDay = "01/" & Format(CDate(tmp), "MM/yyyy")

                                Dim LSpurchDt1stDay_NextMonth As String
                                LSpurchDt1stDay_NextMonth = DateAdd(DateInterval.Month, 1, CDate(LSpurchDt1stDay))

                                Dim LSpurchDtLastDay As String
                                LSpurchDtLastDay = DateAdd(DateInterval.Day, -1, CDate(LSpurchDt1stDay_NextMonth))

                                DeprEnd = Format(DateAdd(DateInterval.Month, Format2Value(tmp), CDate(LSpurchDtLastDay)), "dd/MM/yyyy")
                                DeprEnd = "CONVERT(DATETIME, '" & DeprEnd & "', 103)"
                            End If
                        End If

                        strSqlUpdate = "UPDATE m09AssetAccountInfo SET PurchaseFromType = '" & GetDsValue(pDsHeader, "ContactType") & "', PurchaseFromCustCode = '" & GetDsValue(pDsHeader, "CustCode") & "', " &
                            " PurchaseFromCustName = '" & GetDsValue(pDsHeader, "CustName") & "', PurchaseRef = '" & GetDsValue(pDsHeader, "VoucherNumber") & "', " &
                            " PurchaseCost = PurchaseCost + " & Val(GetDsValue(pDsDetail, "ValueBase", pIndex)) & ", PurchaseDate = CONVERT(DATETIME, '" & GetDsValue(pDsHeader, "SalesDate") & "', 103), PurCalendarPeriod = '" & GetDsValue(pDsHeader, "CalendarPeriod") & "', " &
                            " LedgercodeSales = '" & LedgercodeSales & "', subLedgercodeSales = '" & SubLedgercodeSales & "', LedgercodePurchase = '" & GetDsValue(pDsDetail, "LedgerCode", pIndex) & "', subLedgercodePurchase = '" & SubLedgercodePurchase & "', " &
                            " LedgercodeDeprExpenses = '" & LedgercodeDeprExpenses & "', SubLedgercodeDeprExpenses = '" & SubLedgercodeDeprExpenses & "', AccDeprLedgerCode = '" & AccDeprLedgerCode & "', AccDeprSubLedgerCode = '" & AccDeprSubLedgerCode & "', " &
                            " AssetID = '" & GetDsValue(dsAsset, "AssetNo") & "', AssetCode = '" & GetDsValue(dsAsset, "AssetCode") & "', AssetRegNo = '" & GetDsValue(dsAsset, "AssetRegNo") & "', " &
                            " DeprEnd = " & DeprEnd & ", " &
                            " EntryStaff = '" & vpStaffId & "', EntryDate = GETDATE(), LastAddEditStaff = '" & vpStaffId & "', LastAddEditDate = GETDATE() " &
                            " WHERE code = " & code & ";"
                    End If
                    cls00Connection.UpdateData(strSqlUpdate)

                Case "R"
                    Dim strSql As String = "SELECT TOP 1 * FROM m09AssetAccountInfo WHERE AssetID = " &
             " (SELECT AssetNo FROM m09Asset WHERE AssetCode = '" & GetDsValue(pDsDetail, "RefType", pIndex) & "');"
                    Dim ds As DataSet = cls00Connection.getDataSet(strSql)

                    Dim strSqlUpdate As String = ""

                    If RowCount(ds) > 0 Then
                        strSqlUpdate = "UPDATE m09AssetAccountInfo SET PurchaseCost = PurchaseCost - C.ValueBase, " &
                            " LastAddEditStaff = '" & vpStaffId & "', LastAddEditDate = GETDATE() " &
                            " FROM m09AssetAccountInfo A JOIN m09Asset B ON (A.AssetID = B.AssetNo) " &
                            " JOIN m02PayableDet C ON (B.AssetCode = C.RefType) " &
                            " JOIN m02Payable D ON (C.VoucherNumber = D.VoucherNumber) " &
                            " WHERE B.AssetCode = '" & GetDsValue(pDsDetail, "RefType", pIndex) & "' " &
                            " AND D.VoucherNumber='" & GetDsValue(pDsHeader, "VoucherNumber") & "' " &
                            " AND C.Code = " & GetDsValue(pDsDetail, "Code", pIndex) & "; "
                        cls00Connection.UpdateData(strSqlUpdate)
                    End If
                    strSql = "Select * from m02Payable A Inner Join m02PayableDet B on A.VoucherNumber=B.VoucherNumber 
                            where A.Poststatus='P' And B.RefType='" & GetDsValue(pDsDetail, "RefType", pIndex) & "' 
                            And A.VoucherNumber<>'" & GetDsValue(pDsHeader, "VoucherNumber") & "' Order by A.Code Desc"
                    Using dsAP = cls00Connection.getDataSet(strSql)
                        If RowCount(dsAP) > 0 Then
                            strSqlUpdate = "UPDATE A SET PurchaseRef='" & GetDsValue(dsAP, "VoucherNumber") & "' ,
                                            PurchaseDate =  Convert (Date , '" & CDate(GetDsValue(dsAP, "SalesDate")) & "' , 103 ), PurCalendarPeriod = '" & GetDsValue(dsAP, "CalendarPeriod") & "'
                                            FROM m09AssetAccountInfo A JOIN m09Asset B ON (A.AssetID = B.AssetNo) 
                                            WHERE B.AssetCode = '" & GetDsValue(pDsDetail, "RefType", pIndex) & "' "
                        Else
                            strSqlUpdate = "UPDATE A SET PurchaseRef='' ,
                                            PurchaseDate =  null , PurCalendarPeriod =  ''
                                            FROM m09AssetAccountInfo A JOIN m09Asset B ON (A.AssetID = B.AssetNo) 
                                            WHERE B.AssetCode = '" & GetDsValue(pDsDetail, "RefType", pIndex) & "' "
                        End If
                        cls00Connection.UpdateData(strSqlUpdate)
                    End Using

                    ds.Clear()
                    ds.Dispose()
            End Select
            m09AssetAccountInfo_UpdateAPIN = True
        Catch ex As Exception
            MsgBox("<z09asset.m09AssetAccountInfo_UpdateAPIN" & ex.Message)
        End Try
    End Function
    Public Function PostAssetToRental(pAssetNo As String, pAssetCode As String, pAssetRegNo As String) As Boolean
        Dim internalBranch, PurchaseYear, SqlTmp As String
        SqlTmp = "SELECT * FROM m21RentalItems WHERE ItemSourceID=N'" & cls00Regional.String_Filter(pAssetNo) & "' "
        Using dsCheckDuplicate As DataSet = cls00Connection.getDataSet(SqlTmp)
            If RowCount(dsCheckDuplicate) > 0 Then
                Throw New Exception("This Asset already exist in rental item module.")
            End If
        End Using

        Using dsAsset = cls00Connection.getDataSet("Select * from m09Asset where AssetNo='" & cls00Regional.String_Filter(pAssetNo) & "'")
            If RowCount(dsAsset) = 0 Then
                Throw New Exception("Asset does not exist.")
            End If
            If GetDsValue(dsAsset, "RentalYN") <> "Y" Then
                Throw New Exception("Rental Item " & pAssetNo & " is not rentable.")
            End If
            If vpMod0281 AndAlso GetDsValue(dsAsset, "InternalBranch") = "" Then
                Throw New Exception("Internal Branch is empty.")
            End If
            internalBranch = GetDsValue(dsAsset, "InternalBranch")
        End Using

        SqlTmp = "SELECT PurchaseDate FROM m09AssetAccountInfo WHERE AssetID=N'" & cls00Regional.String_Filter(pAssetNo) & "' 
                        AND AssetCode=N'" & cls00Regional.String_Filter(pAssetCode) & "' 
                        AND AssetRegNo=N'" & cls00Regional.String_Filter(pAssetRegNo) & "' "
        Using dsTmp As DataSet = cls00Connection.getDataSet(SqlTmp)
            If RowCount(dsTmp) = 0 Then
                Throw New Exception("Error!" & vbCrLf & "No purchase records in Asset Account Info.")
            End If
            If IsDate(GetDsValue(dsTmp, "PurchaseDate")) = False Then
                Throw New Exception("Invalid Purchase Date!")
            End If
            PurchaseYear = CDate(GetDsValue(dsTmp, "PurchaseDate")).ToString("yyyy")
        End Using


        Dim FirstChar As String = ""
        Dim RunningNo As String = ""
        Dim LastChar As String = ""
        Dim ItemCode As String = ""
        Dim YearDifference As Decimal = 0
        YearDifference = (Format2Value(PurchaseYear) - 2005) + 1
        Do While YearDifference > 20
            YearDifference = YearDifference - 20
        Loop
        Select Case YearDifference
            Case 1
                FirstChar = "A"
            Case 2
                FirstChar = "B"
            Case 3
                FirstChar = "C"
            Case 4
                FirstChar = "D"
            Case 5
                FirstChar = "E"
            Case 6
                FirstChar = "F"
            Case 7
                FirstChar = "G"
            Case 8
                FirstChar = "H"
            Case 9
                FirstChar = "J"
            Case 10
                FirstChar = "K"
            Case 11
                FirstChar = "L"
            Case 12
                FirstChar = "M"
            Case 13
                FirstChar = "N"
            Case 14
                FirstChar = "P"
            Case 15
                FirstChar = "R"
            Case 16
                FirstChar = "T"
            Case 17
                FirstChar = "V"
            Case 18
                FirstChar = "W"
            Case 19
                FirstChar = "X"
            Case 20
                FirstChar = "Y"
            Case Else
                FirstChar = "A"
        End Select

        RunningNo = cls00DocControl.DocControl_Add2("ITEMCODE", 4)
        RunningNo = RunningNo.Remove(0, 9)
        LastChar = Format2Value(RunningNo) + 1
        If LastChar.Length >= 2 Then
            LastChar = LastChar.Last()
        End If

        ItemCode = FirstChar & RunningNo & LastChar

        Dim rentalItemID = pGenerateRentalItem(pAssetNo, ItemCode, internalBranch)
        If rentalItemID = "" Then Throw New Exception("Generate Rental Item failed.")

        Call pUpdateRentID2AssetAccountInfo(rentalItemID, pAssetNo)
        Call pUpdateRentalPLInfo(pAssetNo, rentalItemID)
        Return True
    End Function
    Private Sub pUpdateRentID2AssetAccountInfo(pRentalItemID As String, pAssetID As String)
        Dim strSql As String = "UPDATE m09AssetAccountInfo SET RentItemID='" & cls00Regional.String_Filter(pRentalItemID) & "'
                                Where AssetID = '" & cls00Regional.String_Filter(pAssetID) & "' "
        cls00Connection.UpdateData(strSql)
    End Sub
    Private Sub pUpdateRentalPLInfo(pAssetID As String, pRentalItemID As String)
        Try
            If cls00Common.pGetFiledValue("m21RentalItemDepreciation", "Code", "AssetID", pAssetID, vpConnStr).Trim.Length > 0 Then
                cls00Connection.UpdateData("UPDATE m21RentalItemDepreciation SET RentalItemID = '" & cls00Regional.String_Filter(pRentalItemID) & "'
                                            , LastAddEditStaff = '" & Strings.Left(cls00Regional.String_Filter(vpStaffId), 25) & "', " _
                                           & " LastAddEditDate = GETDATE() " _
                                           & " WHERE AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'")
            Else
                Dim sqlStr As String = "INSERT INTO m21RentalItemDepreciation(RentalItemID,DisposalAmt,EffectiveUseDate,PARFCOERebate5th,PARFCOERebate6th,PARFCOERebate7th,PARFCOERebate8th,PARFCOERebate9th, " &
                       "PARFCOERebate10th,AccumDepreAmt5th,AccumDepreAmt6th,AccumDepreAmt7th,AccumDepreAmt8th,AccumDepreAmt9th,AccumDepreAmt10th,DisposalAmt5th, " &
                       "DisposalAmt6th,DisposalAmt7th,DisposalAmt8th,DisposalAmt9th,DisposalAmt10th,AssetID,EntryStaff,EntryDate) " &
                       "SELECT '" & cls00Regional.String_Filter(pRentalItemID) & "',DisposalAmt,EffectiveUseDate,PARFCOERebate5th,PARFCOERebate6th,PARFCOERebate7th,PARFCOERebate8th,PARFCOERebate9th, " &
                       "PARFCOERebate10th,AccumDepreAmt5th,AccumDepreAmt6th,AccumDepreAmt7th,AccumDepreAmt8th,AccumDepreAmt9th,AccumDepreAmt10th,DisposalAmt5th, " &
                       "DisposalAmt6th,DisposalAmt7th,DisposalAmt8th,DisposalAmt9th,DisposalAmt10th,AssetID,'" & Strings.Left(cls00Regional.String_Filter(vpStaffId), 25) & "', " &
                       "Getdate() FROM m21RentalItemDepreciation WHERE AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'"
                cls00Connection.UpdateData(sqlStr)
            End If

            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m09AssetAccountInfo WHERE AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "' ")
            If RowCount(dsTmp) <= 0 Then Exit Sub

            Dim PurchaseDate As String = "", DeprStartDate As String = "", DeprEnd As String = ""
            PurchaseDate = GetDsValue(dsTmp, "PurchaseDate")
            DeprStartDate = GetDsValue(dsTmp, "DeprStartDate")
            DeprEnd = GetDsValue(dsTmp, "DeprEnd")
            If IsDate(PurchaseDate) Then
                PurchaseDate = " CONVERT(DATETIME,'" & PurchaseDate & "',103) "
            Else
                PurchaseDate = " NULL "
            End If
            If IsDate(DeprStartDate) Then
                DeprStartDate = " CONVERT(DATETIME,'" & DeprStartDate & "',103) "
            Else
                DeprStartDate = " NULL "
            End If
            If IsDate(DeprEnd) Then
                DeprEnd = " CONVERT(DATETIME,'" & DeprEnd & "',103) "
            Else
                DeprEnd = " NULL "
            End If

            Dim strSql As String = "UPDATE m21RentalItems SET PurchaseCost=" & Format2Value(GetDsValue(dsTmp, "PurchaseCost")) & ", PurchaseDate=" & PurchaseDate & ", " &
                                   "DeprStartDate=" & DeprStartDate & ", DeprStopDate=" & DeprEnd & " 
                                    WHERE RentItemID = '" & cls00Regional.String_Filter(pRentalItemID) & "' "
            cls00Connection.UpdateData(strSql)

            dsTmp.Clear()
            dsTmp.Dispose()

        Catch ex As Exception
            Throw New Exception("<pUpdateRentalPLInfo> " & ex.Message)
        End Try
    End Sub

    Private Function pGenerateRentalItem(pAssetID As String, ByVal pItemCode As String, ByVal pInternalBranch As String) As String
        Dim BranchWH = ""
        Try
            If pInternalBranch = "" Then
                If vpMod0281 = True Then
                    Throw New Exception("Internal Branch is empty.")
                End If
            End If
            BranchWH = pInternalBranch

            Dim intSqlCode As Integer = cls00Common.InitSqlCode("m21RentalItems", "RentItemID", "EntryStaff", vpStaffId, vpConnStr)
            If intSqlCode = 0 Then Return ""

            Dim RentalItemID As String = cls00DocControl.DocControl_Add("REIT", 6, cls00Regional.Period_SetNow())

            Dim strSql As String = "UPDATE m21RentalItems SET " &
                                    "PostStatus = @txtPostStatus, " &
                                    "OperationStatus = @txtOperationStatus, " &
                                    "RentItemID = @txtRentalItemID, " &
                                    "ItemSource = @txtItemSource, " &
                                    "ItemCode = @txtItemCode, " &
                                    "ItemClass = @txtItemClass, " &
                                    "ItemGroup = @txtItemGroup, " &
                                    "Own = @chkOwn, " &
                                    "OwnerID = @txtOwnerID, " &
                                    "ItemBrand = @txtItemBrand, " &
                                    "BillGroup = @txtBillGroup, " &
                                    "ItemSNo = @txtItemSNo, " &
                                    "ItemENGINE_NO = @txtItemENGINE_NO, " &
                                    "ItemCHASIS_NO = @txtItemCHASIS_NO, " &
                                    "InsuranceExcess = @txtInsuranceExcess, " &
                                    "InsuranceExcessOth= @txtInsuranceExcessOth, " &
                                    "SpeedLimit = @txtSpeedLimit, " &
                                    "MileageCap = @txtIULabel, " &
                                    "ItemDescription = @txtDescription, " &
                                    "IULabel = @txtIULabel, " &
                                    "ItemColor = @txtItemColor, " &
                                    "Coe_no = @txtCoe_no, " &
                                    "ItemSourceID = @txtItemSourceID, " &
                                    "ItemModel = @txtItemModel, " &
                                    "ItemCapsRating = @txtItemCapsRating, " &
                                    "CapsRatingUnitMS = @txtCapsRatingUnitMS, " &
                                    "StdRentAccessories = @txtStdRentAccessories, " &
                                    "TechnicalSpecs = @txtTechnicalSpecs, " &
                                    "InternalNotes = @txtInternalNotes, " &
                                    "CurrentLocation = @txtCurrentLocation, " &
                                    "BranchID = @txtBranchID, " &
                                    "RentableQty = @txtRentableQty, " &
                                    "RentedQty = @txtRentedQty, " &
                                    "SchRetnDt = @txtSchRetnDt, " &
                                    "ContactType = @txtContactType, " &
                                    "CustCode = @txtCustCode, " &
                                    "CustName = @txtCustName, " &
                                    "MfgYear = @txtMfgYear, " &
                                    "RegDate = @txtRegDate, " &
                                    "RentalItemValue = @txtRentalItemValue, " &
                                    "BodyType = @txtBodyType, " &
                                    "VehicleType = @txtVehicleType, " &
                                    "Gear = @txtGear, " &
                                    "Passenger = @txtPassenger, " &
                                    "FuelType = @txtFuelType, " &
                                    "TotalLuggage = @txtTotalLuggage, " &
                                    "TotalDoors = @txtTotalDoors, " &
                                    "DriverAgeFrom = @txtDriverAgeFrom, " &
                                    "DriverAgeTo = @txtDriverAgeTo, " &
                                    "DriverLicence = @txtDriverLicence, " &
                                    "CustomerBookingNotes = @txtCustomerBookingNotes, " &
                                    "CustomerBookingNotesHtml = @txtCustomerBookingNotesHtml, " &
                                    "Value = @txtValue, " &
                                    "MarketValue = @txtMarketValue, " &
                                    "MarketCost = @txtMarketCost, " &
                                    "EffectiveDate = @mskEffectiveDate, " &
                                    "PriceCode = @txtPriceCode, " &
                                    "GPSLabel = @txtGPSLabel, " &
                                    "RentalStopDate = @mskRentalStopDate, " &
                                    "ReplacementItem = @chkReplacementItem, " &
                                    "Accon = @chkAccon, " &
                                    "MemberItem = @chkMemberItem, " &
                                    "EntryStaff = @txtEntryStaff, " &
                                    "EntryDate = GetDate(), " &
                                    "LastAddEditStaff = @txtLastAddEditStaff, " &
                                    " CreateDeviceID = @txtCreateDeviceID, " &
                                    " CreateSource = @txtCreateSource, " &
                                    " FlowFrom = @txtFlowFrom, " &
                                    " FlowTo = @txtFlowTo, " &
                                    " EditSource = @txtEditSource, " &
                                    " LastEditDevice = @txtLastEditDevice, " &
                                    "LastAddEditDate = GetDate() " &
                                    "WHERE Code = @Code "

            ' Establish Connection
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            Dim dsLength As New DataSet
            dsLength = pGetTableFields("m21RentalItems", vpConnStr)

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@txtPriceCode", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGPSLabel", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPostStatus", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtOperationStatus", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtRentalItemID", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemSource", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemCode", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemClass", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemGroup", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtOwnerID", SqlDbType.NVarChar)).Value = ""
            cmdSql.Parameters.Add(New SqlParameter("@chkOwn", SqlDbType.VarChar)).Value = "Y"

            cmdSql.Parameters.Add(New SqlParameter("@txtItemBrand", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtBillGroup", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemSNo", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemENGINE_NO", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemCHASIS_NO", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtInsuranceExcess", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtInsuranceExcessOth", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSpeedLimit", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtMileageCap", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDescription", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtIULabel", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemColor", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCoe_no", SqlDbType.NVarChar)).Value = ""
            cmdSql.Parameters.Add(New SqlParameter("@txtItemSourceID", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemModel", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtItemCapsRating", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCapsRatingUnitMS", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtStdRentAccessories", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtTechnicalSpecs", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtInternalNotes", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCurrentLocation", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtBranchID", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtRentableQty", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtRentedQty", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@txtSchRetnDt", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtContactType", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustCode", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCustName", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtMfgYear", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtRegDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtRentalItemValue", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtBodyType", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtVehicleType", SqlDbType.VarChar)).Value = ""
            cmdSql.Parameters.Add(New SqlParameter("@txtGear", SqlDbType.VarChar)).Value = ""
            cmdSql.Parameters.Add(New SqlParameter("@txtPassenger", SqlDbType.Decimal)).Value = 0
            cmdSql.Parameters.Add(New SqlParameter("@txtFuelType", SqlDbType.VarChar)).Value = ""
            cmdSql.Parameters.Add(New SqlParameter("@txtTotalLuggage", SqlDbType.Decimal)).Value = 0
            cmdSql.Parameters.Add(New SqlParameter("@txtTotalDoors", SqlDbType.Decimal)).Value = 0
            cmdSql.Parameters.Add(New SqlParameter("@txtDriverAgeFrom", SqlDbType.Decimal)).Value = 0
            cmdSql.Parameters.Add(New SqlParameter("@txtDriverAgeTo", SqlDbType.Decimal)).Value = 0
            cmdSql.Parameters.Add(New SqlParameter("@txtDriverLicence", SqlDbType.VarChar)).Value = ""

            cmdSql.Parameters.Add(New SqlParameter("@txtCustomerBookingNotes", SqlDbType.VarChar)).Value = ""
            cmdSql.Parameters.Add(New SqlParameter("@txtCustomerBookingNotesHtml", SqlDbType.VarChar)).Value = ""
            cmdSql.Parameters.Add(New SqlParameter("@txtValue", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtMarketValue", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtMarketCost", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@mskEffectiveDate", SqlDbType.DateTime))

            cmdSql.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.VarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            cmdSql.Parameters.Add(New SqlParameter("@mskRentalStopDate", SqlDbType.DateTime)).Value = DBNull.Value
            cmdSql.Parameters.Add(New SqlParameter("@chkReplacementItem", SqlDbType.Bit)).Value = 0
            cmdSql.Parameters.Add(New SqlParameter("@chkMemberItem", SqlDbType.Bit)).Value = 0
            cmdSql.Parameters.Add(New SqlParameter("@chkAccon", SqlDbType.Bit)).Value = 0

            cmdSql.Parameters.Add(New SqlParameter("@txtCreateDeviceID", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)
            cmdSql.Parameters.Add(New SqlParameter("@txtCreateSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
            cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)

            ' Set Parameter Values
            Using dsAsset = cls00Connection.getDataSet("Select * from m09Asset where AssetNo='" & cls00Regional.String_Filter(pAssetID) & "'")
                If RowCount(dsAsset) = 0 Then Return ""
                cmdSql.Parameters("@txtPriceCode").Value = GetDsValue(dsAsset, "PriceCode")
                cmdSql.Parameters("@txtGPSLabel").Value = GetDsValue(dsAsset, "GPSLabel")
                cmdSql.Parameters("@txtItemClass").Value = GetDsValue(dsAsset, "AssetClass")
                cmdSql.Parameters("@txtItemGroup").Value = GetDsValue(dsAsset, "AssetGrp")
                cmdSql.Parameters("@txtItemBrand").Value = GetDsValue(dsAsset, "Make")
                cmdSql.Parameters("@txtItemSNo").Value = GetDsValue(dsAsset, "AssetRegNo")
                cmdSql.Parameters("@txtItemENGINE_NO").Value = GetDsValue(dsAsset, "EngineNo")
                cmdSql.Parameters("@txtDescription").Value = GetDsValue(dsAsset, "Desc1")

                cmdSql.Parameters("@txtItemSourceID").Value = GetDsValue(dsAsset, "AssetNo")
                cmdSql.Parameters("@txtItemModel").Value = GetDsValue(dsAsset, "Model")
                cmdSql.Parameters("@txtItemCapsRating").Value = GetDsValue(dsAsset, "Capacity")
                cmdSql.Parameters("@txtCapsRatingUnitMS").Value = GetDsValue(dsAsset, "CapacityUnitMS")

                cmdSql.Parameters("@txtContactType").Value = GetDsValue(dsAsset, "ContactType")
                cmdSql.Parameters("@txtCustCode").Value = GetDsValue(dsAsset, "CustCode")
                cmdSql.Parameters("@txtCustName").Value = GetDsValue(dsAsset, "CustName")
                cmdSql.Parameters("@txtMfgYear").Value = GetDsValue(dsAsset, "MfgYear")
                cmdSql.Parameters("@txtRegDate").Value = IIf(IsDate(GetDsValue(dsAsset, "RegDate")), GetDsValue(dsAsset, "RegDate"), DBNull.Value)
            End Using
            cmdSql.Parameters("@txtBillGroup").Value = ""
            cmdSql.Parameters("@txtItemCHASIS_NO").Value = ""
            cmdSql.Parameters("@txtInsuranceExcess").Value = ""
            cmdSql.Parameters("@txtInsuranceExcessOth").Value = ""
            cmdSql.Parameters("@txtSpeedLimit").Value = ""
            cmdSql.Parameters("@txtMileageCap").Value = ""
            cmdSql.Parameters("@txtIULabel").Value = ""
            cmdSql.Parameters("@txtItemColor").Value = ""
            cmdSql.Parameters("@txtStdRentAccessories").Value = ""
            cmdSql.Parameters("@txtTechnicalSpecs").Value = ""
            cmdSql.Parameters("@txtInternalNotes").Value = ""
            cmdSql.Parameters("@txtCurrentLocation").Value = ""
            cmdSql.Parameters("@txtBranchID").Value = ""
            cmdSql.Parameters("@txtRentableQty").Value = 1
            cmdSql.Parameters("@txtRentedQty").Value = 0
            cmdSql.Parameters("@txtSchRetnDt").Value = DBNull.Value
            cmdSql.Parameters("@txtRentalItemValue").Value = 0
            cmdSql.Parameters("@txtBodyType").Value = ""
            cmdSql.Parameters("@txtPostStatus").Value = "O"
            cmdSql.Parameters("@txtOperationStatus").Value = "O"
            cmdSql.Parameters("@txtRentalItemID").Value = RentalItemID
            cmdSql.Parameters("@txtItemSource").Value = "ASST"
            cmdSql.Parameters("@txtItemCode").Value = pItemCode
            cmdSql.Parameters("@txtValue").Value = 0
            cmdSql.Parameters("@txtMarketValue").Value = 0
            cmdSql.Parameters("@txtMarketCost").Value = 0
            cmdSql.Parameters("@mskEffectiveDate").Value = DBNull.Value

            cmdSql.Parameters("@txtEntryStaff").Value = vpStaffId
            cmdSql.Parameters("@txtLastAddEditStaff").Value = vpStaffId
            cmdSql.Parameters("@Code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()

            Dim intSqlCodeRental As Integer = cls00Common.InitSqlCode("m21RentalItemsValRevision", "RentalItemID", "EntryStaff", vpStaffId, vpConnStr)
            cls00Connection.UpdateData("UPDATE m21RentalItemsValRevision SET Value = 0, " &
                "  EffectiveDate = null," &
                "  MarketValue =0," &
                "  MarketCost =0," &
                "  RentalItemID = '" & RentalItemID & "'," &
                "  ItemCode = '" & pItemCode & "'," &
                "  Status = 'P'," &
                "  EntryStaff = '" & vpStaffId & "'," &
                "  EntryDate = GetDate()," &
                "  LastEditStaff = '" & vpStaffId & "'," &
                "  LastEditDate = GetDate()" &
                "  WHERE Code = '" & intSqlCodeRental & "' ")
            If BranchWH <> "" Then
                cls00Connection.UpdateData("update m21RentalItems set BranchWH='" & cls00Regional.String_Filter(BranchWH) & "' where Code='" & intSqlCode & "'")
            End If
            ' Close Connection 
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
            Return RentalItemID
        Catch ex As Exception
            Throw New Exception("<pGenerateRentalItem> " & ex.Message)
        End Try
    End Function

End Class
