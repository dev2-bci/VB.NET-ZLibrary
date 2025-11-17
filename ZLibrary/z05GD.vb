Public Class z05GD
    Public Function InitSqlCode_Vehi(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_Vehi = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",REG_NO,Rev) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & New Random().Next & "','" & Strings.Left(New Random().Next, 3) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_Vehi = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode_Vehi> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_05GD(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_05GD = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ") VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ')"

            If cls00Connection.UpdateDataZW88(strInsert) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSetZW88("SELECT ID FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_05GD = dsTemp.Tables(0).Rows(0)!ID.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode_05GD> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_FinBank(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_FinBank = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",code) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 4) & "' )"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT SqlCode FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_FinBank = dsTemp.Tables(0).Rows(0)!SqlCode.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode_FinBank> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_hphire88(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_hphire88 = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",ic_no) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 15) & "' )"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT SqlCode FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_hphire88 = dsTemp.Tables(0).Rows(0)!SqlCode.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode_hphire88> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_VehiType(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_VehiType = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Type) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 2) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_VehiType = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode_VehiType> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_Source(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_Source = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Source) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 2) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_Source = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode_VehiType> " & ex.Message)
        End Try
        '[teckann/]
    End Function

    Public Function GetFinBankName(ByVal BankCode As String) As String
        GetFinBankName = ""
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW88("select name from hpbank88 where code='" & cls00Regional.String_Filter(BankCode) & "'")
        If RowCount(ds) >= 0 Then
            GetFinBankName = GetDsValue(ds, "name")
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Sub PostZA_NameComp(ByVal PCODE As String)
        Dim vRsHpHire88 As DataSet
        vRsHpHire88 = cls00Connection.getDataSetZW88("SELECT * FROM hphire88 WHERE 1 = 1 and SqlCode=" & PCODE)
        If RowCount(vRsHpHire88) <= 0 Then Exit Sub
        Dim vRsZACOY As New DataSet
        Dim vSqlZACOY As String, vId As String, vRocNos As String, vICType As String, vName As String, vTel As String, vTel2 As String, vFax As String, vHp As String, vAddr1 As String, vAddS As String, vAddB As String
        Dim vBill1 As String, vBillS As String, vBillB As String, vBlaCode As String, vRocDate As String, vComp As String, vvId As String, vEmail As String, vWebLoginID As String, vWebLoginPassWord As String, vWebAccessLevel As Integer
        Dim vWebOneTimePassWord As String, vDriveLicIssueDate As String, vDriveLicExp As String, vRace As String, vCountryBirth As String, vInChargeID As String, vSalesman As String,
            vContactPerson As String
        Dim vHireCode As String
        Dim vGstRegNo As String = "", vSalesGrp As String = "", vCompanyGrp As String = "", vLocateGrp As String = "", vIsPrivate As String
        Dim vchkGstInclusive As Integer = 0
        Dim dsFieldLength As New DataSet
        dsFieldLength = pGetTableFields("M03COMPANY", vpConnStr)

        If vppGSTInclusiveOnNewContacts Then
            vchkGstInclusive = 1
        Else vchkGstInclusive = 0
        End If

        With vRsHpHire88
            vId = Left(GetDsValue(vRsHpHire88, "ic_no"), pGetFieldLength(dsFieldLength, "ID"))
            vvId = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "ic_no")) 'For update purpose
            vRocNos = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "ic_no"))
            vICType = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "local"))
            vName = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "Name"), pGetFieldLength(dsFieldLength, "Name")))
            vTel = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone1"))
            'vIsPrivate = IIf(GetDsValue(vRsHpHire88, "IsPrivate") <> "", IIf(GetDsValue(vRsHpHire88, "IsPrivate") = True, 1, 0), 0)
            If GetDsValue(vRsHpHire88, "IsPrivate") <> "" Then
                vIsPrivate = IIf(GetDsValue(vRsHpHire88, "IsPrivate") = True, 1, 0)
            Else
                vIsPrivate = 0
            End If
            If GetDsValue(vRsHpHire88, "phone2") <> "" And vTel <> "" Then
                vTel = vTel & "/" & cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone2"))
            ElseIf GetDsValue(vRsHpHire88, "phone2") <> "" And vTel = "" Then
                vTel = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone2"))
            End If
            vTel2 = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone1"))
            If GetDsValue(vRsHpHire88, "phone2") <> "" And vTel2 <> "" Then
                vTel2 = vTel2 & "/" & cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone2"))
            ElseIf GetDsValue(vRsHpHire88, "phone2") <> "" And vTel2 = "" Then
                vTel2 = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone2"))
            End If
            If GetDsValue(vRsHpHire88, "phone4") <> "" And vTel2 <> "" Then
                vTel2 = vTel2 & "/" & cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone4"))
            ElseIf GetDsValue(vRsHpHire88, "phone4") <> "" And vTel2 = "" Then
                vTel2 = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone4"))
            End If
            vHp = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone4"))
            vFax = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "phone5"))
            vAddr1 = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "addr1"), pGetFieldLength(dsFieldLength, "ADDRESS1")))
            vAddS = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "addr2"), pGetFieldLength(dsFieldLength, "ADDSTREET")))
            vAddB = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "addr3"), pGetFieldLength(dsFieldLength, "ADDBUILDING")))
            If IsDate(GetDsValue(vRsHpHire88, "Drv_dt")) Then
                vDriveLicIssueDate = " convert(datetime,'" & GetDsValue(vRsHpHire88, "Drv_dt") & "',103) "
            Else
                vDriveLicIssueDate = " null "
            End If
            If IsDate(GetDsValue(vRsHpHire88, "Drv_exp")) Then
                vDriveLicExp = " convert(datetime,'" & GetDsValue(vRsHpHire88, "Drv_exp") & "',103) "
            Else
                vDriveLicExp = " null "
            End If
            vRace = GetDsValue(vRsHpHire88, "Race")
            vCountryBirth = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "Nationality"))
            If cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "baddr1")) = "" Then
                vBill1 = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "addr1"), pGetFieldLength(dsFieldLength, "BILLADDRESS1")))
                vBillS = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "addr2"), pGetFieldLength(dsFieldLength, "BILLSTREET")))
                vBillB = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "addr3"), pGetFieldLength(dsFieldLength, "BILLBUILDING")))
            Else
                vBill1 = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "baddr1"), pGetFieldLength(dsFieldLength, "BILLADDRESS1")))
                vBillS = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "baddr2"), pGetFieldLength(dsFieldLength, "BILLSTREET")))
                vBillB = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "baddr3"), pGetFieldLength(dsFieldLength, "BILLBUILDING")))
            End If
            vBlaCode = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "bla_code"))
            vComp = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "local"))
            vRocDate = IIf(IsDate(vRsHpHire88.Tables(0).Rows(0)!DOB) = False, " NULL ", " convert(smalldatetime,'" & GetDsValue(vRsHpHire88, "DOB") & "',103) ")
            vEmail = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "EMAIL"))
            vWebLoginID = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "WebLoginID"))
            vWebLoginPassWord = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "WebLoginPassWord"))
            vWebAccessLevel = Val(GetDsValue(vRsHpHire88, "WebAccessLevel"))
            vWebOneTimePassWord = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "WebOneTimePassWord"))

            '[RAGU]20130613 ST201303-71
            vInChargeID = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "InChargeID"), pGetFieldLength(dsFieldLength, "InChargeID")))
            vSalesman = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "Salesman"), pGetFieldLength(dsFieldLength, "Salesman")))
            vHireCode = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "HirerCode"))
            vContactPerson = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "ContactPerson"), pGetFieldLength(dsFieldLength, "ContactPerson")))

            vCompanyGrp = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "CompanyGroup"), pGetFieldLength(dsFieldLength, "CompanyGroup")))
            vSalesGrp = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "SalesGRP"), pGetFieldLength(dsFieldLength, "SalesGRP")))
            vLocateGrp = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "LocateGRP"), pGetFieldLength(dsFieldLength, "LocateGRP")))

            vGstRegNo = cls00Regional.String_Filter(Left(GetDsValue(vRsHpHire88, "GSTRegNo"), pGetFieldLength(dsFieldLength, "GSTNos")))
            Dim GengrateID_Onece As Boolean = False
            If GScompanyno Is Nothing Then cls05ZWheels.Parameter_Retrieve()
            For Each vComNo As String In GScompanyno
                Dim Constr As String = cls00Connection.setConnStrReturn(vpSqlServer, vComNo)
                If Constr = "" Then Continue For

                If UCase(vComp) = "C" Then
                    vSqlZACOY = "SELECT * FROM M03COMPANY WHERE ID = '" & vId & "' OR RocNos = '" & vvId & "' "
                    vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)
                    If vppPostZAOverwriteContactsSalesmanIncharge = False And RowCount(vRsZACOY) > 0 Then
                        vSalesman = GetDsValue(vRsZACOY, "Salesman")
                        vInChargeID = GetDsValue(vRsZACOY, "InChargeID")
                    End If
                    If RowCount(vRsZACOY) <= 0 Then
                        '[RAGU]20130613 ST201303-71
                        vSqlZACOY = "INSERT INTO M03COMPANY (ID, NAME, TELEPHONE, FAX, ADDRESS1, " &
                                    "ADDSTREET, ADDBUILDING, BILLADDRESS1, BILLSTREET, BILLBUILDING, SOURCE," &
                                    "RocNos, RocRegDate,ContactPersonEmail,WebLoginID,WebLoginPassWord,WebAccessLevel,WebOneTimePassWord," &
                                    "InChargeID,Salesman,ContactPerson, GSTNos, CompanyGroup, SalesGrp, LocateGrp, IsPrivate, chkGSTInclusive  ) " &
                                    "VALUES ('" & vId & "', '" & vName & "', '" & vTel2 & "', '" &
                                    vFax & "', '" & vAddr1 & "', '" & vAddS & "', '" & vAddB & "', '" &
                                    vBill1 & "', '" & vBillS & "', '" & vBillB & "', 'ZWHI', '" &
                                    vRocNos & "', " & vRocDate & ",'" & vEmail & "','" & vWebLoginID & "','" & vWebLoginPassWord & "','" & vWebAccessLevel & "','" &
                                    vWebOneTimePassWord & "','" & vInChargeID & "','" & vSalesman & "','" & vContactPerson & "','" & vGstRegNo & "','" & vSalesGrp & "','" &
                                    vCompanyGrp & "', '" & vLocateGrp & "', " & vIsPrivate & ", " & vchkGstInclusive & ")"
                    Else
                        '[RAGU]20130613 ST201303-71
                        vSqlZACOY = "UPDATE M03COMPANY SET NAME = '" & vName & "', TELEPHONE = '" & vTel2 & "', " &
                                    "FAX = '" & vFax & "', " & "ADDRESS1 = '" & vAddr1 & "', SOURCE = 'ZWDS', " &
                                    "ADDSTREET = '" & vAddS & "', ADDBUILDING = '" & vAddB & "', " &
                                    "BILLADDRESS1 = '" & vBill1 & "', BILLSTREET = '" & vBillS & "', " &
                                    "BILLBUILDING = '" & vBillB & "',WebLoginID='" & vWebLoginID & "',WebLoginPassWord='" & vWebLoginPassWord &
                                    "',WebAccessLevel='" & vWebAccessLevel & "',WebOneTimePassWord='" & vWebOneTimePassWord & "' ,RocNos = '" & vRocNos & "', " &
                                    "RocRegDate = " & vRocDate & ",ContactPersonEmail='" & vEmail & "' ,InChargeID='" & vInChargeID &
                                    "' ,Salesman='" & vSalesman & "' ,ContactPerson='" & vContactPerson & "'," & "GSTNos = '" & vGstRegNo &
                                    "' ,CompanyGroup = '" & vCompanyGrp & "', SalesGRP ='" & vSalesGrp & "', LocateGRP ='" & vLocateGrp &
                                    "', IsPrivate=" & vIsPrivate & " WHERE ID = '" & vId & "' OR RocNos = '" & vvId & "' "

                    End If

                    cls00Connection.UpdateData(vSqlZACOY, Constr)
                    cls00Connection.UpdateData("update m03Company set BillTelephone=Telephone, BillTelephone2=Telephone2, 
                        BillMobile=Mobile, BillFax=Fax where ID = '" & vId & "'")
                    cls00Connection.setConnStr(vpSqlServer, Trim(vComNo))
                    vpConnStr = vpConnStrComp

                    Dim CompanyCode As Decimal = cls00Common.pGetSqlCode("m03Company", "ID", vId, vpConnStr)
                    If CompanyCode <> 0 Then
                        Call cls03Contact.m03ContactMaster_SyncCompany(CompanyCode, False)
                    End If

                    cls00Connection.setConnStr(vpSqlServer, Trim(vpCompanyNo))
                    vpConnStr = vpConnStrComp
                Else 'not company
                    If Len(GetDsValue(vRsHpHire88, "ic_no")) > 10 And vComp = "F" Then
                        vSqlZACOY = "SELECT * FROM M03PERSON WHERE NRIC = '" & vRocNos & "'"
                        vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)

                        If RowCount(vRsZACOY) <= 0 Then
                            If GengrateID_Onece = False Then
                                vId = cls05ZWheels.zDocControl_Add(Left(Replace(cls00Regional.String_Filter(vName), "'", ""), 2))
                            End If
                            GengrateID_Onece = True
                        End If

                    Else
                        vSqlZACOY = "SELECT * FROM M03PERSON WHERE ID = '" & vId & "' OR NRIC = '" & vvId & "' "
                        vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)
                    End If

                    If RowCount(vRsZACOY) <= 0 Then
                        vSqlZACOY = "INSERT INTO M03PERSON (IsPrivate, ID, NAME, TelHome, TelFax, ADDRESS1, " &
                                    "ADDSTREET, ADDBUILDING, BILLADDRESS1, BILLSTREET, BILLBUILDING, SOURCE," &
                                    "ICType,NRIC, DateBirth, Status, TelMobile,Email,WebLoginID,WebLoginPassWord,WebAccessLevel,WebOneTimePassWord,DriveLicIssueDate,DriveLicExp,Race,CountryBirth,chkGSTInclusive) " &
                                    "VALUES (" & vIsPrivate & ",'" & vId & "', '" & vName & "', '" & vTel & "', '" &
                                    vFax & "', '" & vAddr1 & "', '" & vAddS & "', '" & vAddB & "', '" &
                                    vBill1 & "', '" & vBillS & "', '" & vBillB & "', 'ZWHI', '" & vICType & "'," &
                                    "'" & vRocNos & "', " & vRocDate & ",'" & vBlaCode & "','" & vHp & "','" & vEmail & "','" & vWebLoginID & "','" & vWebLoginPassWord & "','" & vWebAccessLevel & "','" & vWebOneTimePassWord & "'," & vDriveLicIssueDate & "," & vDriveLicExp & ",'" & cls00Regional.String_Filter(vRace) & "','" & vCountryBirth & "', " & vchkGstInclusive & ")"
                    Else
                        vSqlZACOY = "UPDATE M03PERSON SET NAME = '" & vName & "', TelHome = '" & vTel & "', " &
                                    "TelFax = '" & vFax & "', " & "ADDRESS1 = '" & vAddr1 & "', SOURCE = 'ZWDS', " &
                                    "ADDSTREET = '" & vAddS & "', ADDBUILDING = '" & vAddB & "', " &
                                    "BILLADDRESS1 = '" & vBill1 & "', BILLSTREET = '" & vBillS & "', " &
                                    "BILLBUILDING = '" & vBillB & "',ICType='" & vICType & "', NRIC = '" & vRocNos & "',WebLoginID='" & vWebLoginID & "', WebLoginPassWord='" & vWebLoginPassWord & "',WebAccessLevel='" & vWebAccessLevel & "',WebOneTimePassWord='" & vWebOneTimePassWord & "', " &
                                    "DateBirth = " & vRocDate & ",STATUS='" & vBlaCode & "',TelMobile='" & vHp & "',Email='" & vEmail & "',DriveLicIssueDate=" & vDriveLicIssueDate & ",DriveLicExp=" & vDriveLicExp & ",Race='" & cls00Regional.String_Filter(vRace) & "',CountryBirth='" & vCountryBirth & "' " &
                                    ", IsPrivate=" & vIsPrivate & " WHERE ID = '" & vId & "' OR NRIC = '" & vvId & "' "
                    End If

                    cls00Connection.UpdateData(vSqlZACOY, Constr)
                    cls00Connection.UpdateData("update M03PERSON set BillTelHome=TelHome, BillTelMobile=TelMobile, 
                        BillTelFax=TelFax  where ID = '" & vId & "'")

                    Dim ds As New DataSet
                    ds = cls00Connection.getDataSet("select * from M03PERSON where id='" & cls00Regional.String_Filter(vId) & "'", Constr)
                    If RowCount(ds) > 0 Then
                        If cls03Contact.pInsert2ContactMaster("PERSON", GetDsValue(ds, "ID"), GetDsValue(ds, "NAME"), GetDsValue(ds, "NAME"), vRocNos, vRocDate, 0, "", GetDsValue(ds, "NAME"),
                                                        Strings.Left(GetDsValue(ds, "LOCATEGRP"), 20), Strings.Left(GetDsValue(ds, "SALESGRP"), 20), Strings.Left(GetDsValue(ds, "PERSONGROUP"), 25),
                                                        "", "", vTel, vFax, vHp, vEmail, Strings.Left(GetDsValue(ds, "AddBlock"), 10),
                                                        Strings.Left(GetDsValue(ds, "AddNos"), 10), Strings.Left(GetDsValue(ds, "AddFloor"), 10), Strings.Left(GetDsValue(ds, "AddUnit"), 10), vAddr1, vAddS, vAddB,
                                                        Strings.Left(GetDsValue(ds, "AddPostal"), 10), Strings.Left(GetDsValue(ds, "AddState"), 50), Strings.Left(GetDsValue(ds, "AddCity"), 50), Strings.Left(GetDsValue(ds, "AddCountry"), 50), vTel, vFax, vHp,
                                                        vEmail, Strings.Left(GetDsValue(ds, "BillBlock"), 10), Strings.Left(GetDsValue(ds, "BillNos"), 10),
                                                       Strings.Left(GetDsValue(ds, "BillFloor"), 10), Strings.Left(GetDsValue(ds, "BillUnit"), 10), vBill1,
                                                       vBillS, vBillB, Strings.Left(GetDsValue(ds, "BillPostal"), 20),
                                                        Strings.Left(GetDsValue(ds, "BillState"), 50), Strings.Left(GetDsValue(ds, "BillCity"), 50), Strings.Left(GetDsValue(ds, "BillCountry"), 50),
                                                        vpStaffId, Format(Now, "dd/MM/yyyy"), vpStaffId, Format(Now, "dd/MM/yyyy"), "", vWebLoginID, vWebLoginPassWord, vWebAccessLevel, vWebOneTimePassWord, GetDsValue(ds, "WebLevel"), Val(GetDsValue(ds, "DiscountPct")), GetDsValue(ds, "LoginID"), GetDsValue(ds, "Password"), GetDsValue(ds, "PriceGroup"), Constr) = False Then MsgBox("UPDATE TO ContactMaster Error!")
                    End If
                    ds.Clear() : ds.Dispose()

                End If


            Next

            'Update the ZACompany field in HPDSSB88
            If UCase(vComp) = "C" Then
                vSqlZACOY = "UPDATE HPHIRE88 SET ZACOMPANY = 'Y' WHERE ic_no = '" & vvId & "'"
            Else
                vSqlZACOY = "UPDATE HPHIRE88 SET ZAPERSON = 'Y' WHERE ic_no = '" & vvId & "'"
            End If

            cls00Connection.UpdateDataZW88(vSqlZACOY)
            'MsgBox(vvId)
            'MsgBox(vHireCode)
            'MsgBox(PCODE)
            Call cls07Maintain.EventLog_Insert(vpStaffId, "Z05GD", vvId, "POST", Now, 0, 0, 0, vHireCode, "", PCODE)
        End With

        'vRsDateBase.Clear() : vRsDateBase = Nothing
    End Sub

    Public Sub UnPostZA_NameComp(ByVal PCODE As String)
        Dim vRsHpHire88 As DataSet
        vRsHpHire88 = cls00Connection.getDataSetZW88("SELECT * FROM hphire88 WHERE 1 = 1 and SqlCode=" & PCODE)
        If RowCount(vRsHpHire88) <= 0 Then Exit Sub
        Dim vRsZACOY As New DataSet
        Dim vSqlZACOY As String, vId As String, vRocNos As String, vICType As String, vName As String, vTel As String, vTel2 As String, vFax As String, vHp As String, vAddr1 As String, vAddS As String, vAddB As String
        Dim vBill1 As String, vBillS As String, vBillB As String, vBlaCode As String, vRocDate As String, vComp As String, vvId As String, vEmail As String, vWebLoginID As String, vWebLoginPassWord As String, vWebAccessLevel As Integer
        Dim vWebOneTimePassWord As String, vDriveLicIssueDate As String, vDriveLicExp As String, vRace As String, vCountryBirth As String, vInChargeID As String, vSalesman As String
        Dim vHireCode As String

        With vRsHpHire88
            vId = Left(GetDsValue(vRsHpHire88, "ic_no"), 10)
            vvId = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "ic_no")) 'For update purpose
            vRocNos = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "ic_no"))
            vICType = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "local"))
            vName = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "Name"))
            vHireCode = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "HirerCode"))
            vComp = cls00Regional.String_Filter(GetDsValue(vRsHpHire88, "local"))
            '
            Dim dsExist As New DataSet
            dsExist = cls00Connection.getDataSet("SELECT Custcode FROM m02Sales WHERE CustCode = '" & vId & "'")

            If RowCount(dsExist) > 0 Then
                MsgBox("This client has Sales transaction .. cannot be UnPosted", vbCritical)
                dsExist.Clear()
                dsExist.Dispose()
                Exit Sub
            End If

            'Dim dsExist As New DataSet
            dsExist = cls00Connection.getDataSet("SELECT CustomerCode FROM m02Recv WHERE CustomerCode = '" & vId & "'")
            If RowCount(dsExist) > 0 Then
                MsgBox("This client has Receipt transaction .. cannot be UnPosted", vbCritical)
                dsExist.Clear()
                dsExist.Dispose()
                Exit Sub
            End If

            dsExist = cls00Connection.getDataSet("SELECT CustomerCodeAcc FROM m02Recv WHERE CustomerCodeAcc = '" & vId & "'")
            If RowCount(dsExist) > 0 Then
                MsgBox("This client has Receipt transaction .. cannot be UnPosted", vbCritical)
                dsExist.Clear()
                dsExist.Dispose()
                Exit Sub
            End If

            dsExist = cls00Connection.getDataSet("SELECT CustCode FROM m02RecvDet WHERE CustCode = '" & vId & "'")
            If RowCount(dsExist) > 0 Then
                MsgBox("This client has Receipt transaction .. cannot be UnPosted", vbCritical)
                dsExist.Clear()
                dsExist.Dispose()
                Exit Sub
            End If

            'Dim dsExist As New DataSet
            dsExist = cls00Connection.getDataSet("SELECT CustCode FROM m02Payable WHERE CustCode = '" & vId & "'")
            If RowCount(dsExist) > 0 Then
                MsgBox("This client has Payment transaction .. cannot be UnPosted", vbCritical)
                dsExist.Clear()
                dsExist.Dispose()
                Exit Sub
            End If

            'Dim dsExist As New DataSet
            dsExist = cls00Connection.getDataSet("SELECT CustomerCode FROM m02Payv WHERE CustomerCode = '" & vId & "'")
            If RowCount(dsExist) > 0 Then
                MsgBox("This client has Payment transaction .. cannot be UnPosted", vbCritical)
                dsExist.Clear()
                dsExist.Dispose()
                Exit Sub
            End If

            dsExist = cls00Connection.getDataSet("SELECT CustomerCodeAcc FROM m02Payv WHERE CustomerCodeAcc = '" & vId & "'")
            If RowCount(dsExist) > 0 Then
                MsgBox("This client has Payment transaction .. cannot be UnPosted", vbCritical)
                dsExist.Clear()
                dsExist.Dispose()
                Exit Sub
            End If

            dsExist = cls00Connection.getDataSet("SELECT CustCode FROM m02PayvDet WHERE CustCode = '" & vId & "'")
            If RowCount(dsExist) > 0 Then
                MsgBox("This client has Payment transaction .. cannot be UnPosted", vbCritical)
                dsExist.Clear()
                dsExist.Dispose()
                Exit Sub
            End If

            'Dim dsExist As New DataSet
            dsExist = cls00Connection.getDataSet("SELECT CustCode FROM m02JrnvDet WHERE CustCode = '" & vId & "'")
            If RowCount(dsExist) > 0 Then
                MsgBox("This client has Journal transaction .. cannot be UnPosted", vbCritical)
                dsExist.Clear()
                dsExist.Dispose()
                Exit Sub
            End If

            '
            Dim GengrateID_Onece As Boolean = False
            If GScompanyno Is Nothing Then cls05ZWheels.Parameter_Retrieve()
            For Each vComNo As String In GScompanyno
                Dim Constr As String = cls00Connection.setConnStrReturn(vpSqlServer, vComNo)
                If Constr = "" Then Continue For


                If UCase(vComp) = "C" Then
                    vSqlZACOY = "SELECT * FROM M03COMPANY WHERE ID = '" & vId & "' OR RocNos = '" & vvId & "' "
                    vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)

                    If RowCount(vRsZACOY) > 0 Then
                        vSqlZACOY = "Delete from M03COMPANY WHERE ID = '" & vId & "' OR RocNos = '" & vvId & "' "
                    End If

                    cls00Connection.UpdateData(vSqlZACOY, Constr)

                    vSqlZACOY = "Delete from M03ContactMaster WHERE ContID = '" & vId & "'"
                    cls00Connection.UpdateData(vSqlZACOY, Constr)


                Else 'not company
                    If Len(GetDsValue(vRsHpHire88, "ic_no")) > 10 And vComp = "F" Then
                        vSqlZACOY = "SELECT * FROM M03PERSON WHERE NRIC = '" & vRocNos & "'"
                        vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)

                    Else
                        vSqlZACOY = "SELECT * FROM M03PERSON WHERE ID = '" & vId & "' OR NRIC = '" & vvId & "' "
                        vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)
                    End If

                    If RowCount(vRsZACOY) > 0 Then
                        If Len(GetDsValue(vRsHpHire88, "ic_no")) > 10 And vComp = "F" Then
                            vSqlZACOY = "Delete FROM M03PERSON WHERE NRIC = '" & vRocNos & "'"
                            'vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)

                        Else
                            vSqlZACOY = "Delete FROM M03PERSON WHERE ID = '" & vId & "' OR NRIC = '" & vvId & "' "
                            'vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)
                        End If

                        'vSqlZACOY = "Delete from M03PERSON WHERE ID = '" & vId & "' OR NRIC = '" & vvId & "' "
                        cls00Connection.UpdateData(vSqlZACOY, Constr)
                    End If


                    vSqlZACOY = "Delete from M03ContactMaster WHERE ContID = '" & vId & "'"
                    cls00Connection.UpdateData(vSqlZACOY, Constr)

                    'ds.Clear() : ds.Dispose()

                End If


            Next

            'Update the ZACompany field in HPDSSB88
            If UCase(vComp) = "C" Then
                vSqlZACOY = "UPDATE HPHIRE88 SET ZACOMPANY = 'N' WHERE ic_no = '" & vvId & "'"
            Else
                vSqlZACOY = "UPDATE HPHIRE88 SET ZAPERSON = 'N' WHERE ic_no = '" & vvId & "'"
            End If

            cls00Connection.UpdateDataZW88(vSqlZACOY)
            Call cls07Maintain.EventLog_Insert(vpStaffId, "Z05GD", vvId, "UNPOST", Now, 0, 0, 0, vHireCode, "", PCODE)

            MsgBox("UnPost Record Successfully!", vbInformation)
        End With

        'vRsDateBase.Clear() : vRsDateBase = Nothing
    End Sub
    '[sen]
    ' For Promotion Type
    Public Function InitSqlCode_PT(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_PT = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & " ,  EntryStaff ) VALUES ('" & strSysPrefix & "','" & Strings.Left(New Random().Next, 10) & "' , '" & pSqlField2Value & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT SQLCode FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "'   AND EntryStaff ='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_PT = dsTemp.Tables(0).Rows(0)!SQLCode.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_BlackListType(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_BlackListType = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Type) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ',':')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_BlackListType = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_FloorInterest(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2Value As String, ByVal pSqlField2Value2 As String, ByVal pConnStr As String) As Integer
        InitSqlCode_FloorInterest = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & "='" & pSqlField2Value & "' And FloortType='" & pSqlField2Value2 & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(FloortType ," & pSqlField & " ,EntryDate , EntryStaff ) VALUES ('" & pSqlField2Value2 & "','" & pSqlField2Value & "', GetDate() ,'" & vpStaffName & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & pSqlField2Value & "' And FloortType='" & pSqlField2Value2 & "'", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_FloorInterest = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode> " & ex.Message)
        End Try
    End Function


    Public Function InitSqlCode_InsCompany(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_InsCompany = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",Code) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','" & Strings.Left(New Random().Next, 4) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT SQLCode FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_InsCompany = dsTemp.Tables(0).Rows(0)!SQLCode.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode_InsCompany> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_hpevent(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_hpevent = 0
        Try
            If cls00Connection.UpdateDataZW("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ") VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ')" ','" & Strings.Left(New Random().Next, 15) & "' ,ic_no

            If cls00Connection.UpdateDataZW(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSetZW("SELECT UPDTSQID FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_hpevent = dsTemp.Tables(0).Rows(0)!UPDTSQID.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05GD.InitSqlCode_hpevent> " & ex.Message)
        End Try
    End Function
    Public Function pICNOAndFinCodeExistM03Contact(SqlCode As String, pPromt As Boolean) As Boolean
        pICNOAndFinCodeExistM03Contact = False
        Dim ContID As String = cls00Common.pGetFiledValue("hpbank88", "ContID", "SQLCode", SqlCode, vpConnStrZW88)
        Dim ds = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(ContID) & "'")
        Dim FinCode As String = cls00Common.pGetFiledValue("hpbank88", "Code", "SQLCode", SqlCode, vpConnStrZW88)
        Dim ds1 = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(FinCode) & "'")
        If RowCount(ds) > 0 And RowCount(ds1) > 0 And ContID.ToUpper <> FinCode.ToUpper Then
            If pPromt = True Then MsgBox("Finance Code And IC No Exist Contact Master")
            pICNOAndFinCodeExistM03Contact = True
        End If
        ds.Dispose() : ds1.Dispose()
    End Function
    Public Function pContactIDExistM03Contact(Code As String, pPromt As Boolean) As Boolean
        pContactIDExistM03Contact = True
        Dim ContactID As String = cls00Common.pGetFiledValue("hpbank88", "ContactID", "Code", Code, vpConnStrZW88)
        Dim ds = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(ContactID) & "'")
        If RowCount(ds) > 0 Then
        Else
            If pPromt = True Then MsgBox(Code & " is not link account, please go Setup > Finance / Bank to POST ZA")
            pContactIDExistM03Contact = False
        End If
        ds.Dispose()
    End Function
    Public Function pGetFinanceContactID(SqlCode As String) As String
        pGetFinanceContactID = ""
        Dim ContactID = cls00Common.pGetFiledValue("hpbank88", "ContactID", "SQLCode", SqlCode, vpConnStrZW88)
        If ContactID <> "" Then pGetFinanceContactID = ContactID
        Dim ContID As String = cls00Common.pGetFiledValue("hpbank88", "ContID", "SQLCode", SqlCode, vpConnStrZW88)
        Dim ds_ContID = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(ContID) & "'")
        If RowCount(ds_ContID) > 0 Then
            pGetFinanceContactID = ContID
            Exit Function
        End If
        Dim Code As String = cls00Common.pGetFiledValue("hpbank88", "Code", "SQLCode", SqlCode, vpConnStrZW88)
        Dim ds_Code = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(Code) & "'")
        If RowCount(ds_Code) > 0 Then
            pGetFinanceContactID = Code
            Exit Function
        End If
    End Function
    Public Sub PostZA_FinComp(ByVal PCODE As String)
        PostZA_FinComp(PCODE, False)
    End Sub
    Public Sub PostZA_FinComp(ByVal PCODE As String, pPromt As String)
        Dim vDsHpBank88 As DataSet
        vDsHpBank88 = cls00Connection.getDataSetZW88("SELECT * FROM hpbank88 WHERE 1 = 1 and SqlCode=" & PCODE)
        If RowCount(vDsHpBank88) <= 0 Then Exit Sub
        If pICNOAndFinCodeExistM03Contact(PCODE, pPromt) = True Then
            If pPromt = True Then MsgBox("Finance Code and ICNO both exist in ContactMaster")
            Exit Sub
        End If
        Dim vContactID = pGetFinanceContactID(PCODE)
        Dim vRsZACOY As New DataSet
        Dim vSqlZACOY As String, vId As String, vName As String, vTel As String, vTel2 As String, vFax As String, vAddr1 As String, vAddS As String, vAddB As String, vBill1 As String, vBillS As String, vBillB As String, vvId As String

        vId = vContactID
        vvId = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "CODE"))
        If vId = "" Then vId = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "ContID"))
        If vId = "" Then vId = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "CODE"))
        vName = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "NAME"))
        vTel = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "PHONE1"))
        If GetDsValue(vDsHpBank88, "phone2") <> "" And vTel <> "" Then
            vTel = vTel & "/" & cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "phone2"))
        ElseIf GetDsValue(vDsHpBank88, "phone2") <> "" And vTel = "" Then
            vTel = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "phone2"))
        End If
        vTel2 = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "phone1"))
        If GetDsValue(vDsHpBank88, "phone2") <> "" And vTel2 <> "" Then
            vTel2 = vTel2 & "/" & cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "phone2"))
        ElseIf GetDsValue(vDsHpBank88, "phone2") <> "" And vTel2 = "" Then
            vTel2 = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "phone2"))
        End If
        vFax = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "PHONE3"))
        vAddr1 = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "Addr1"))
        vAddS = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "Addr2"))
        vAddB = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "Addr3"))
        vBill1 = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "addr1"))
        vBillS = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "addr2"))
        vBillB = cls00Regional.String_Filter(GetDsValue(vDsHpBank88, "addr3"))
        If GScompanyno Is Nothing Then cls05ZWheels.Parameter_Retrieve()
        For Each vComNo As String In GScompanyno
            Dim Constr As String = cls00Connection.setConnStrReturn(vpSqlServer, vComNo)
            If Constr = "" Then Continue For

            vSqlZACOY = "SELECT * FROM M03COMPANY WHERE ID = '" & vId & "' OR RocNos = '" & vvId & "' "
            vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)

            If RowCount(vRsZACOY) <= 0 Then
                vSqlZACOY = "INSERT INTO M03COMPANY (ID, NAME, TELEPHONE, FAX, ADDRESS1, " &
                            "ADDSTREET, ADDBUILDING, BILLADDRESS1, BILLSTREET, BILLBUILDING, SOURCE) " &
                            "VALUES ('" & vId & "', '" & vName & "', '" & vTel2 & "', '" &
                            vFax & "', '" & vAddr1 & "', '" & vAddS & "', '" & vAddB & "', '" &
                            vBill1 & "', '" & vBillS & "', '" & vBillB & "', 'ZWFI')"
            Else
                vSqlZACOY = "UPDATE M03COMPANY SET NAME = '" & vName & "', TELEPHONE = '" & vTel2 & "', " &
                            "FAX = '" & vFax & "', " & "ADDRESS1 = '" & vAddr1 & "', SOURCE = 'ZWFI', " &
                            "ADDSTREET = '" & vAddS & "', ADDBUILDING = '" & vAddB & "', " &
                            "BILLADDRESS1 = '" & vBill1 & "', BILLSTREET = '" & vBillS & "', " &
                            "BILLBUILDING = '" & vBillB & "' WHERE ID = '" & vId & "'"
            End If

            cls00Connection.UpdateData(vSqlZACOY, Constr)

            cls00Connection.setConnStr(vpSqlServer, Trim(vComNo))
            vpConnStr = vpConnStrComp

            Dim CompanyCode As Decimal = cls00Common.pGetSqlCode("m03Company", "ID", vId, vpConnStr)
            If CompanyCode <> 0 Then
                Call cls03Contact.m03ContactMaster_SyncCompany(CompanyCode, False)
            End If
        Next
        cls00Connection.UpdateDataZW88("Update hpbank88 set ContactID='" & vId & "' where SqlCode=" & PCODE)
        cls00Connection.setConnStr(vpSqlServer, Trim(vpCompanyNo))
        vpConnStr = vpConnStrComp

        'Update the ZACompany field in HPDSSB88
        vSqlZACOY = "UPDATE hpbank88 SET ZACOMPANY = 'Y' WHERE CODE = '" & vvId & "'"
        cls00Connection.UpdateDataZW88(vSqlZACOY)
    End Sub
    Public Function pHPDSSBContactIDExistM03Contact(Code As String, pDealerOrSalesman As String, pPromt As Boolean) As Boolean
        pHPDSSBContactIDExistM03Contact = True
        Dim ContactID As String = cls00Common.pGetFiledValue("hpdssb88", "ContactID", "Code", Code, vpConnStrZW88)
        Dim ds = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(ContactID) & "'")
        If RowCount(ds) > 0 Then
        Else
            If pPromt = True Then MsgBox(Code & " is not link account, please go Setup > " & pDealerOrSalesman & " to POST ZA")
            pHPDSSBContactIDExistM03Contact = False
        End If
        ds.Dispose()
    End Function
    Public Function pHPDSSBICNOAndCodeExistM03Contact(SqlCode As String, pPromt As Boolean) As Boolean
        pHPDSSBICNOAndCodeExistM03Contact = False
        Dim ContID As String = cls00Common.pGetFiledValue("hpdssb88", "NRIC", "SQLCode", SqlCode, vpConnStrZW88)
        Dim ds = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(ContID) & "'")
        Dim Code As String = cls00Common.pGetFiledValue("hpdssb88", "Code", "SQLCode", SqlCode, vpConnStrZW88)
        Dim ds1 = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(Code) & "'")
        If RowCount(ds) > 0 And RowCount(ds1) > 0 And ContID.ToUpper <> Code.ToUpper Then
            If pPromt = True Then MsgBox("Code And NRIC  Exist Contact Master")
            pHPDSSBICNOAndCodeExistM03Contact = True
        End If
        ds.Dispose() : ds1.Dispose()
    End Function
    Public Function pGetDSSBContactID(SqlCode As String) As String
        pGetDSSBContactID = ""
        Dim ContactID As String = cls00Common.pGetFiledValue("hpdssb88", "ContactID", "SQLCode", SqlCode, vpConnStrZW88)
        If ContactID <> "" Then pGetDSSBContactID = ContactID
        Dim ICNO As String = cls00Common.pGetFiledValue("hpdssb88", "NRIC", "SQLCode", SqlCode, vpConnStrZW88)
        Dim ds_ICNO = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(ICNO) & "'")
        If RowCount(ds_ICNO) > 0 Then
            pGetDSSBContactID = ICNO
            Exit Function
        End If
        Dim Code As String = cls00Common.pGetFiledValue("hpdssb88", "Code", "SQLCode", SqlCode, vpConnStrZW88)
        Dim ds_Code = cls00Connection.getDataSet("select  * From m03ContactMaster where isnull(ContID,'')<>'' and ContID = '" & cls00Regional.String_Filter(Code) & "'")
        If RowCount(ds_Code) > 0 Then
            pGetDSSBContactID = Code
            Exit Function
        End If
    End Function
    Public Sub PostZA_DSSBComp(ByVal PCODE As String)
        PostZA_DSSBComp(PCODE, False)
    End Sub
    Public Sub PostZA_DSSBComp(ByVal PCODE As String, pPromt As Boolean)
        Dim vRsZACOY As New DataSet
        vRsZACOY = cls00Connection.getDataSetZW88("select * from hpdssb88 where SQLCode='" & PCODE & "'")
        Dim vSqlZACOY As String
        Dim vId, vvId, vName, vTel, vFax, vAddr1, vAddS, vAddB, vBill1, vBillS, vBillB, vContactPerson, vGSTNos As String
        If pHPDSSBICNOAndCodeExistM03Contact(PCODE, pPromt) = True Then
            If pPromt = True Then MsgBox("Code and NRIC both exist in ContactMaster")
            Exit Sub
        End If
        Dim vContactID = pGetDSSBContactID(PCODE)
        vId = cls00Regional.String_Filter(vContactID)
        vvId = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "NRIC"))
        If vId = "" Then vId = vvId ' post default using NRIC
        If vId = "" Then vId = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "Code"))
        vName = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "Name"))
        vTel = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "phone1"))
        If GetDsValue(vRsZACOY, "phone2") <> "" And vTel <> "" Then
            vTel = vTel & "/" & GetDsValue(vRsZACOY, "phone2")
        ElseIf GetDsValue(vRsZACOY, "phone2") <> "" And vTel = "" Then
            vTel = GetDsValue(vRsZACOY, "phone2")
        End If
        vFax = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "phone3"))
        vAddr1 = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "Addr1"))
        vAddS = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "Addr2"))
        vAddB = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "Addr3"))
        vBill1 = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "Addr1"))
        vBillS = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "Addr2"))
        vBillB = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "Addr3"))
        vContactPerson = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "contact"))
        vGSTNos = cls00Regional.String_Filter(GetDsValue(vRsZACOY, "GSTNos"))

        cls05ZWheels.Parameter_Retrieve()
        For Each vComNo As String In GScompanyno
            Dim Constr As String = cls00Connection.setConnStrReturn(vpSqlServer, vComNo)
            If Constr = "" Then Continue For

            vSqlZACOY = "SELECT * FROM M03COMPANY WHERE ID = '" & vId & "'" ' OR RocNos = '" & vvId & "' "
            vRsZACOY = cls00Connection.getDataSet(vSqlZACOY, Constr)

            If RowCount(vRsZACOY) <= 0 Then
                vSqlZACOY = "INSERT INTO M03COMPANY (ID, NAME, TELEPHONE, FAX, ADDRESS1, " &
                            "ADDSTREET, ADDBUILDING, BILLADDRESS1, BILLSTREET, BILLBUILDING, SOURCE," &
                            "RocNos, ContactPerson, GSTNos) " &
                            "VALUES ('" & vId & "', '" & vName & "', '" & vTel & "', '" &
                            vFax & "', '" & vAddr1 & "', '" & vAddS & "', '" & vAddB & "', '" &
                            vBill1 & "', '" & vBillS & "', '" & vBillB & "', 'ZWDS', '" &
                            vvId & "', '" & vContactPerson & "', '" & vGSTNos & "')"
            Else
                vSqlZACOY = "UPDATE M03COMPANY SET NAME = '" & vName & "', TELEPHONE = '" & vTel & "', " &
                            "FAX = '" & vFax & "', " & "ADDRESS1 = '" & vAddr1 & "', SOURCE = 'ZWDS', " &
                            "ADDSTREET = '" & vAddS & "', ADDBUILDING = '" & vAddB & "', " &
                            "BILLADDRESS1 = '" & vBill1 & "', BILLSTREET = '" & vBillS & "', GSTNos = '" & vGSTNos & "', " &
                            "BILLBUILDING = '" & vBillB & "',RocNos = '" & vvId & "',ContactPerson='" & vContactPerson & "' WHERE ID = '" & vId & "'" ' OR RocNos = '" & vvId & "' "
            End If

            cls00Connection.UpdateData(vSqlZACOY, Constr)

            cls00Connection.setConnStr(vpSqlServer, Trim(vComNo))
            vpConnStr = vpConnStrComp

            Dim CompanyCode As Decimal = cls00Common.pGetSqlCode("m03Company", "ID", vId, vpConnStr)
            If CompanyCode <> 0 Then
                Call cls03Contact.m03ContactMaster_SyncCompany(CompanyCode, False)
            End If
        Next
        cls00Connection.UpdateDataZW88("update HPDSSB88 set ContactID='" & vId & "' where sqlCode=" & PCODE)
        cls00Connection.setConnStr(vpSqlServer, Trim(vpCompanyNo))
        vpConnStr = vpConnStrComp

        vSqlZACOY = "UPDATE HPDSSB88 SET ZACOMPANY = 'Y' WHERE SQLCode = '" & PCODE & "'"
        cls00Connection.UpdateDataZW88(vSqlZACOY)

    End Sub

    Public Function checkBankLimit(ByVal pFinance As String) As Boolean
        Try
            Dim IsBDRevolving As Boolean = True

            Dim dsBank As DataSet = cls00Connection.getDataSetZW88("SELECT * FROM HPBANK88 WHERE CODE ='" & cls00Regional.String_Filter(pFinance) & "'")
            If RowCount(dsBank) > 0 Then
                IsBDRevolving = IIf(GetDsValue(dsBank, "IsBDRevolving") = "", True, GetDsValue(dsBank, "IsBDRevolving"))

                Dim sqlDB As String

                If GSBDExcludeAlreadyPayPrinciple Then
                    If IsBDRevolving Then
                        sqlDB = "UPDATE HPBANK88 SET BDLoanCurrent = Bal_Hire " _
                            & " FROM HPBANK88 AS A JOIN " _
                            & " (SELECT FINANCE, SUM(IsNull(loan, 0) - ISNULL(TOT_R78PPD, 0)) AS Bal_Hire " _
                            & " FROM " & vpSqlDatabaseZW & ".dbo.HPBLOK01 WHERE FINANCE = '" & cls00Regional.String_Filter(pFinance) & "' " _
                            & " AND AC_Status='O' " _
                            & " GROUP BY FINANCE) AS B ON (A.CODE = B.FINANCE) " _
                            & " WHERE CODE ='" & cls00Regional.String_Filter(pFinance) & "';"
                    Else
                        sqlDB = "UPDATE HPBANK88 SET BDLoanCurrent = Bal_Hire " _
                            & " FROM HPBANK88 AS A JOIN " _
                            & " (SELECT FINANCE, SUM(IsNull(loan, 0)) AS Bal_Hire " _
                            & " FROM " & vpSqlDatabaseZW & ".dbo.HPBLOK01 WHERE FINANCE = '" & cls00Regional.String_Filter(pFinance) & "' " _
                            & " AND AC_Status<>'V' " _
                            & " GROUP BY FINANCE) AS B ON (A.CODE = B.FINANCE) " _
                            & " WHERE CODE ='" & cls00Regional.String_Filter(pFinance) & "';"
                    End If
                Else
                    sqlDB = "UPDATE HPBANK88 SET BDLoanCurrent = Bal_Hire " _
                        & " FROM HPBANK88 AS A JOIN " _
                        & " (SELECT FINANCE, SUM(IsNull(loan, 0)+IsNull(interest, 0)) AS Bal_Hire " _
                        & " FROM " & vpSqlDatabaseZW & ".dbo.HPBLOK01 WHERE FINANCE = '" & cls00Regional.String_Filter(pFinance) & "' " _
                        & IIf(IsBDRevolving, " AND AC_Status='O' ", " AND AC_Status<>'V' ") _
                        & " GROUP BY FINANCE) AS B ON (A.CODE = B.FINANCE) " _
                        & " WHERE CODE ='" & cls00Regional.String_Filter(pFinance) & "';"
                End If

                cls00Connection.UpdateDataZW88(sqlDB)

                sqlDB = "UPDATE HPBANK88 SET BDCreditCurrent = Bal_OS " _
                    & " FROM HPBANK88 AS A JOIN " _
                    & " (SELECT FINANCE,SUM(IsNull(Loan, 0)+IsNull(Interest, 0)-IsNull(Tot_InsPd, 0)-IsNull(Rebate, 0)-IsNull(Over_Short, 0)) AS Bal_OS " _
                    & " FROM " & vpSqlDatabaseZW & ".dbo.HPBLOK01 WHERE FINANCE = '" & cls00Regional.String_Filter(pFinance) & "' " _
                    & " AND AC_Status='O' " _
                    & " GROUP BY FINANCE) AS B ON (A.CODE = B.FINANCE) " _
                    & " WHERE CODE ='" & cls00Regional.String_Filter(pFinance) & "';"

                cls00Connection.UpdateDataZW88(sqlDB)
            End If

            checkBankLimit = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function checkBankLimit(ByVal pCode As Decimal, ByVal pFinance As String, ByVal pBal_Hire As Decimal, ByVal pBal_OS As Decimal, ByRef pPromptLoanMsg As String, ByRef pPromptCreditMsg As String) As Boolean
        checkBankLimit = False
        Try
            If pFinance.Trim <> "" Then
                Dim currentLoanAmt As Decimal = 0
                Dim BDLoanBlockAmt As Decimal = 0, BDLoanLimitPct As Decimal = 0, BDLoanBlockPct As Decimal = 0
                Dim BDLoanLimitAmt As Decimal = 0
                Dim IsBDRevolving As Boolean = True
                Dim currentCreditAmt As Decimal = 0, BDCreditBlockAmt As Decimal = 0, BDCreditLimitAmt As Decimal = 0
                Dim loanAppliedAmt As Decimal = 0, loanApproveAmt As Decimal = 0

                Dim dsBank As DataSet = cls00Connection.getDataSetZW88("SELECT * FROM HPBANK88 WHERE CODE ='" & cls00Regional.String_Filter(pFinance) & "'")
                If RowCount(dsBank) > 0 Then
                    BDLoanBlockAmt = Val(GetDsValue(dsBank, "BDLoanBlockAmt"))
                    BDLoanBlockPct = Val(GetDsValue(dsBank, "BDLoanBlockPct"))

                    BDLoanLimitAmt = Val(GetDsValue(dsBank, "BDLoanLimitAmt"))
                    BDLoanLimitPct = Val(GetDsValue(dsBank, "BDLoanLimitPct"))
                    IsBDRevolving = IIf(GetDsValue(dsBank, "IsBDRevolving") = "", True, GetDsValue(dsBank, "IsBDRevolving"))

                    BDCreditBlockAmt = Val(GetDsValue(dsBank, "BDCreditBlockAmt"))
                    BDCreditLimitAmt = Val(GetDsValue(dsBank, "BDCreditLimitAmt"))
                End If

                If BDLoanLimitAmt <> 0 Or BDLoanBlockAmt <> 0 Or BDCreditLimitAmt <> 0 Or BDCreditBlockAmt <> 0 Then
                    If BDLoanLimitAmt <> 0 Or BDLoanBlockAmt <> 0 Then
                        Dim sqlDB As String
                        sqlDB = "SELECT SUM(IsNull(loan, 0)+IsNull(interest, 0)) As Bal_Hire FROM hpblok01 WHERE Finance= '" & cls00Regional.String_Filter(pFinance) & "'" & IIf(IsBDRevolving, " And AC_Status='O' ", " And AC_Status<>'V' ") & " And Code<>" & pCode

                        Dim dsDB As DataSet = cls00Connection.getDataSetZW(sqlDB)
                        If RowCount(dsDB) > 0 Then
                            currentLoanAmt = Val(GetDsValue(dsDB, "Bal_Hire", 0, 0))
                        End If

                        loanAppliedAmt = Format2Value(pBal_Hire) + currentLoanAmt

                        dsDB.Clear()
                        dsDB.Dispose()
                    End If

                    If BDCreditLimitAmt <> 0 Or BDCreditBlockAmt <> 0 Then
                        Dim sqlDB1 As String
                        sqlDB1 = "SELECT SUM(IsNull(Loan, 0)+IsNull(Interest, 0)-IsNull(Tot_InsPd, 0)-IsNull(Rebate, 0)-IsNull(Over_Short, 0)) As Bal_OS FROM hpblok01 WHERE Finance= '" & cls00Regional.String_Filter(pFinance) & "' And AC_Status='O' And Code<>" & pCode
                        Dim dsDB As DataSet = cls00Connection.getDataSetZW(sqlDB1)

                        If RowCount(dsDB) > 0 Then
                            currentCreditAmt = Val(GetDsValue(dsDB, "Bal_OS"))
                        End If

                        loanApproveAmt = Format2Value(pBal_OS) + currentCreditAmt
                    End If
                End If

                If BDLoanBlockAmt <> 0 Then
                    If loanAppliedAmt >= BDLoanBlockAmt Then
                        pPromptLoanMsg = "Loan Amount for " & GetDsValue(dsBank, "NAME") & " is " & BDLoanBlockAmt & " of " & loanAppliedAmt
                        Exit Function
                    End If
                End If

                If BDLoanLimitAmt <> 0 Then
                    If loanAppliedAmt >= BDLoanLimitAmt Then
                        pPromptLoanMsg = "Loan Amount for " & GetDsValue(dsBank, "NAME") & " is " & BDLoanLimitAmt & " of " & loanAppliedAmt
                    End If
                End If

                If BDCreditBlockAmt <> 0 Then
                    If loanApproveAmt >= BDCreditBlockAmt Then
                        pPromptCreditMsg = "Credit Limit for " & GetDsValue(dsBank, "NAME") & " is " & loanApproveAmt & " of " & BDCreditBlockAmt
                        Exit Function
                    End If
                End If

                If BDCreditLimitAmt <> 0 Then
                    If loanApproveAmt >= BDCreditLimitAmt Then
                        pPromptCreditMsg = "Credit Limit for " & GetDsValue(dsBank, "NAME") & " is " & loanApproveAmt & " of " & BDCreditLimitAmt
                    End If
                End If
            End If

            checkBankLimit = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub Vehicle_GetARFAmount(ByVal omv As Decimal, ByRef arf As Decimal, ByVal arfPct As Decimal)
        If omv <= 20000 Then
            arf = cls00Regional.Number_Round(omv, 2)
            If arfPct = 0 Or arfPct = 100 Or arfPct = 140 Or arfPct = 180 Then
                arfPct = 100
            End If
        ElseIf omv <= 50000 Then
            arf = Math.Ceiling(cls00Regional.Number_Round(20000 + (omv - 20000) * 1.4, 2))
            If arfPct = 0 Or arfPct = 100 Or arfPct = 140 Or arfPct = 180 Then
                arfPct = 140
            End If
        Else
            arf = Math.Ceiling(cls00Regional.Number_Round(20000 + 30000 * 1.4 + (omv - 50000) * 1.8, 2))
            If arfPct = 0 Or arfPct = 100 Or arfPct = 140 Or arfPct = 180 Then
                arfPct = 180
            End If
        End If
    End Sub


    Public Function pGetDssb88Code(ByVal pCode As String) As String
        pGetDssb88Code = ""
        Try
            pGetDssb88Code = cls00Common.pGetFiledValue("hpdssb88", "CODE", "ContactID", pCode, vpConnStrZW88)
            If pGetDssb88Code.Trim.Length <= 0 Then
                pGetDssb88Code = cls00Common.pGetFiledValue("hpdssb88", "CODE", "NRIC", pCode, vpConnStrZW88)
                If pGetDssb88Code.Trim.Length <= 0 Then
                    pGetDssb88Code = cls00Common.pGetFiledValue("hpdssb88", "CODE", "Code", pCode, vpConnStrZW88)
                End If
            End If

        Catch ex As Exception
            pGetDssb88Code = ""
        End Try
    End Function

    Public Function pGetBank88Code(ByVal pCode As String) As String
        pGetBank88Code = ""
        Try
            pGetBank88Code = cls00Common.pGetFiledValue("HPBANK88", "CODE", "ContactID", pCode, vpConnStrZW88)
            If pGetBank88Code.Trim.Length <= 0 Then
                pGetBank88Code = cls00Common.pGetFiledValue("HPBANK88", "CODE", "ContID", pCode, vpConnStrZW88)
                If pGetBank88Code.Trim.Length <= 0 Then
                    pGetBank88Code = cls00Common.pGetFiledValue("HPBANK88", "CODE", "Code", pCode, vpConnStrZW88)
                End If
            End If
        Catch ex As Exception
            pGetBank88Code = ""
        End Try
    End Function

    Public Function Get4DigitRegNo(ByVal regNo As String) As String
        If vppAutoFomatRegNo4Digit Then
            Dim aryReg As String() = Text.RegularExpressions.Regex.Split(regNo, "\d+")
            If aryReg.Count > 2 Then
                Return regNo
            End If
            Dim mc As Text.RegularExpressions.MatchCollection = Text.RegularExpressions.Regex.Matches(regNo, "\d+")
            If mc.Count = 1 Then
                Dim match As Text.RegularExpressions.Match = mc(0)
                Dim digit As String = regNo.Substring(match.Index, match.Length)
                digit = digit.PadLeft(4, "0")
                If aryReg.Count = 2 Then
                    Return aryReg(0) & digit & aryReg(1)
                Else
                    Return aryReg(0) & digit
                End If
            Else
                Return regNo
            End If
        Else
            Return regNo
        End If
    End Function

End Class
