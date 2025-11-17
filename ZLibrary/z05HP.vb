Imports ZSelection
Imports System.Windows.Forms
Imports System.Data.SqlClient
Imports Z05HP

Public Class z05HP
    Public Function InitSqlCode_HPMAST(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_HPMAST = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",hp_ac,IC_NO,AGMT_DT,DUE_1ST,INs_DAY,rev) VALUES ('" _
                                      & strSysPrefix & "','" & pSqlField2Value & "','" & Strings.Left(New Random().Next, 20) & "','" & Strings.Left(New Random().Next, 15) & "',convert(datetime,'" & Now & "',103),convert(datetime,'" & Now & "',103),0,'')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_HPMAST = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05HP.InitSqlCode_HPMAST> " & ex.Message)
        End Try
    End Function

    Public Function VHP01_HPMAST01_HPAC_Exist(vHP_ac As String, Optional ByRef vReg_Rev As String = "") As Boolean
        Try
            VHP01_HPMAST01_HPAC_Exist = False
            Dim ds As New DataSet
            ds = cls00Connection.getDataSetZW("SELECT * FROM HPMAST01 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
            If RowCount(ds) <= 0 Then
                VHP01_HPMAST01_HPAC_Exist = False
                vReg_Rev = ""
            Else
                VHP01_HPMAST01_HPAC_Exist = True
                vReg_Rev = GetDsValue(ds, "Reg_no")
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function VHP01_HPMAST01_LockStatusCheck(ByVal vHP_ac As String, ByVal vReceiptNo As String) As Boolean
        VHP01_HPMAST01_LockStatusCheck = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW("SELECT * FROM HPMAST01 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
        If RowCount(ds) > 0 Then
            If GetDsValue(ds, "lock_status") = "L" Then
                MsgBox("HP Acct " & cls00Regional.String_Filter(vHP_ac) & " is Locked! You cannot UPDATE/REVERSE this Receipt " & vReceiptNo & "", vbCritical)
                Exit Function
            End If
            VHP01_HPMAST01_LockStatusCheck = True
        Else
            VHP01_HPMAST01_LockStatusCheck = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function VHP01_HPMAST01_LockCollectionStatusCheck(ByVal vHP_ac As String) As Boolean
        VHP01_HPMAST01_LockCollectionStatusCheck = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW("SELECT * FROM HPMAST01 WHERE HP_AC = '" & cls00Regional.String_Filter(vHP_ac) & "'")
        If RowCount(ds) > 0 Then
            If GetDsValue(ds, "LockTrans_Status") = "L" Then
                VHP01_HPMAST01_LockCollectionStatusCheck = True
            End If
        Else
            VHP01_HPMAST01_LockCollectionStatusCheck = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function HPTRAN01_JournalNo(pHP_AC As String) As String
        Dim vpRsHPTRAN01 As New DataSet
        vpRsHPTRAN01 = cls00Connection.getDataSetZW("SELECT TOP 1 HP_AC, Rec_Dt, Rec_No, Journal_No FROM HPTRAN01 WHERE " & _
                    "HP_AC = '" & cls00Regional.String_Filter(pHP_AC) & "' " & _
                    "ORDER BY Rec_Dt DESC, CODE DESC ")

        If RowCount(vpRsHPTRAN01) > 0 Then
            HPTRAN01_JournalNo = GetDsValue(vpRsHPTRAN01, "Journal_No")
        Else
            HPTRAN01_JournalNo = ""
        End If
        vpRsHPTRAN01.Clear()
        vpRsHPTRAN01.Dispose()
    End Function

    Public Sub modHP_calDueAmt(pRsHPMAST01 As DataSet, ByVal i As Integer, pRsHPCOMP01 As DataSet, ByVal sms As Boolean)
        'Declare local variables to cater HPMAST01 values
        Dim lDueMth As Integer, lDueAmt As Double, lNxtInsDt As Date, lInsNo As Integer, lInsPd As Integer, lInsNoLeft As Integer, lInsDay As Integer, lInsAmt As Double, _
            lFstInsAmt As Double, lLstInsAmt As Double, lInsBal As Double, lLteBal As Double, lLteDue As Double, lLtePct As Single, lFinance As String, lMortgage As String, _
            lAct As String, lHpAcc As String, lIcNo As String, MIinsMth As Decimal

        'Declare local variables to cater HPCOMP01 values
        Dim lAddSc5 As Integer, lDueDays As Integer
        Dim LNAddnLateSvcChg As Double, LNsc4_fee As Double, LNLateIntOS As Double
        With pRsHPCOMP01
            'Set local variabels with values from Recordset HPCOMP01
            lAddSc5 = Val(GetDsValue(pRsHPCOMP01, "AddSc5A"))
            lDueDays = Val(GetDsValue(pRsHPCOMP01, "DueDays"))
            LNsc4_fee = Val(GetDsValue(pRsHPCOMP01, "sc4_fee"))
        End With

        With pRsHPMAST01
            'Set local variables with values from Recordset HPMAST01
            lHpAcc = GetDsValue(pRsHPMAST01, "hp_Ac", i)
            lIcNo = GetDsValue(pRsHPMAST01, "ic_no", i)
            If IsDate(GetDsValue(pRsHPMAST01, "nxt_insdt", i)) Then '[ANDREW] ST201210-15 Add in the IF condition, if not when nxt_insdt is NULL will coz error
                lNxtInsDt = IIf(IsDate(GetDsValue(pRsHPMAST01, "nxt_insdt", i)), GetDsValue(pRsHPMAST01, "nxt_insdt", i), DBNull.Value)
            End If
            lInsNo = Val(GetDsValue(pRsHPMAST01, "no_ins", i))
            lInsPd = Val(GetDsValue(pRsHPMAST01, "no_inspd", i))
            lInsNoLeft = lInsNo - lInsPd
            lInsDay = Val(GetDsValue(pRsHPMAST01, "ins_day", i))
            lInsAmt = Val(GetDsValue(pRsHPMAST01, "ins_amt", i))
            lFstInsAmt = Val(GetDsValue(pRsHPMAST01, "fst_ins", i))
            lLstInsAmt = Val(GetDsValue(pRsHPMAST01, "lst_ins", i))
            lInsBal = Val(GetDsValue(pRsHPMAST01, "bal_ins", i))
            lLteBal = Val(GetDsValue(pRsHPMAST01, "bal_lte", i))
            lFinance = GetDsValue(pRsHPMAST01, "finance", i)
            lMortgage = GetDsValue(pRsHPMAST01, "mortgage", i)
            lAct = GetDsValue(pRsHPMAST01, "act", i)
            lLtePct = IIf(Val(GetDsValue(pRsHPMAST01, "ZRecLateInt", i)) = 0, cls05ZWheels.P0rate(lFinance, lMortgage, lAct, lNxtInsDt), Val(GetDsValue(pRsHPMAST01, "ZRecLateInt", i)))

            If Val(GetDsValue(pRsHPMAST01, "hp_SC4_FEE", i)) <> 0 Then
                LNsc4_fee = Val(GetDsValue(pRsHPMAST01, "hp_SC4_FEE", i))
            End If

            'Declare temporarily variables
            Dim tmpNxtInsDt As Date, tmpInsPd As Integer
            tmpNxtInsDt = lNxtInsDt : tmpInsPd = lInsPd
            'Initialise local variables
            lDueMth = 0
            lDueAmt = 0
            Do While tmpNxtInsDt.Date <= Now.Date And lDueMth < lInsNoLeft
                lDueMth = lDueMth + 1
                tmpInsPd = tmpInsPd + 1
                If tmpInsPd = 1 Then
                    'Get first installment amount
                    lDueAmt = lDueAmt + lFstInsAmt
                ElseIf tmpInsPd + 1 = lInsNo Then
                    'Get last installment amount
                    lDueAmt = lDueAmt + lLstInsAmt
                Else
                    'Get installment amount
                    lDueAmt = lDueAmt + lInsAmt
                End If

                If tmpNxtInsDt.Date >= Now.Date Then
                    Exit Do
                Else
                    tmpNxtInsDt = cls05ZWheels.P0calday(tmpNxtInsDt, 1, lInsDay)
                End If
            Loop

            lDueAmt = lDueAmt + lInsBal
            lLteDue = 0
            LNLateIntOS = 0
            'Get the late due amount
            If DateDiff(DateInterval.Day, lNxtInsDt, (Now.Date.AddDays(lAddSc5))) > lDueDays Then
                lLteDue = cls05ZWheels.P0due_lte(lDueMth, Now.Date.AddDays(lAddSc5), lNxtInsDt, lFstInsAmt, lInsAmt, lLstInsAmt, lLtePct, lInsDay, lInsPd, lInsNo, lHpAcc, LNmth:=MIinsMth)
            End If
            LNLateIntOS = lLteDue
            lLteDue = lLteDue + LNsc4_fee
            If LNLateIntOS > 0 Then
                If GSAddnLateSvcChgBasedOnDueMonth Then
                    LNAddnLateSvcChg = Val(GetDsValue(pRsHPMAST01, "AddnLateChrg", i)) * MIinsMth
                Else
                    LNAddnLateSvcChg = Val(GetDsValue(pRsHPMAST01, "AddnLateChrg", i))
                End If
            End If
        End With

        'Insert records into Table HpRepS4 for reporting purpose
        Call modHP_AddRecRepS4(lHpAcc, lIcNo, "H", lDueAmt, lLteDue, lLteBal, lAddSc5, LNLateIntOS, LNsc4_fee, LNAddnLateSvcChg)

        Dim remark2 As String = "REPO NOTICE ISSUED Dated : " & Now.Date & Chr(13) & " Arrears       :  " & Val(lDueAmt) & Chr(13) & " OS Late Int   :  " & Val(lLteDue)
        Call PINSERTHPACEVENT("REPONOTICE", Now().Date, vpStaffId, CDbl(Val(lDueAmt & "") + Val(lLteDue & "")), remark2, "HP", "ISSUE REPO NOTICE", lHpAcc, GetDsValue(pRsHPMAST01, "reg_no", i), Now.Date)
        'End If
        If sms = True Then
            If PSmsHirerSend_REPO(lHpAcc, Val(lDueAmt), Val(lLteDue)) = False Then
                MsgBox("This Message Send to SMS Server Error , Please Call Support Staff ! ")
            End If
        End If

        Exit Sub
errHandler:
        MsgBox(Err.Number & "  " & Err.Description)
        Resume Next
    End Sub

    Public Sub modHP_AddRecRepS4(ByVal pHpAcc As String, ByVal pIcNo As String, ByVal pType As String, _
                    ByVal pDueAmt As Double, ByVal pLteDue As Double, ByVal pLteBal As Double, ByVal pAddSc5 As Integer, ByVal pLateIntOS As Double, ByVal psc4_fee As Double, ByVal pAddnLateSvcChg As Double)
        Dim lSqlStr As String

        lSqlStr = "INSERT INTO HPREPS4 (Hp_Ac, Ic_No, HGJ, Due_Amt, Lte_Due, Bal_Lte, AddDays,LateIntOS,sc4_fee,AddnLateSvcChg) " & _
                  "VALUES ('" & Strings.Left(cls00Regional.String_Filter(pHpAcc), 20) & "','" & Strings.Left(cls00Regional.String_Filter(pIcNo), 15) & _
                  "','" & cls00Regional.String_Filter(pType) & "'," & Val(cls00Regional.Nothing_toString(pDueAmt)) & "," & Val(cls00Regional.Nothing_toString(pLteDue)) & "," & Val(cls00Regional.Nothing_toString(pLteBal)) & "," & Val(cls00Regional.Nothing_toString(pAddSc5)) & "," & Val(pLateIntOS) & "," & Val(psc4_fee) & "," & Val(pAddnLateSvcChg) & ")" '7 fields
        cls00Connection.UpdateDataZWrep(lSqlStr)
    End Sub

    Public Function PSmsHirerSend_REPO(ByVal vhp_ac As String, ByVal vdue_amt As Double, ByVal vlte_due As String) As Boolean
        PSmsHirerSend_REPO = True
        Dim RS2 As New DataSet
        RS2 = cls00Connection.getDataSetZW("select HP_AC,reg_no,ic_no,bal_ins,Nxt_insdt,bal_lte,CHKHP4THSCHSMS from hpmast01 WHERE HP_AC='" & cls00Regional.String_Filter(vhp_ac) & "'")
        If RowCount(RS2) > 0 Then
            Dim SMS As String, phone1 As String = "", phone2 As String = "", phone3 As String = "", phone4 As String = ""
            If vppSMSMethod = "RAPIDSMSS" And vppSMSServerDB <> "" Then
                SMS = GetDsValue(RS2, "reg_no") & ": Pls note that your instalment is overdue. Kindly make pyt immediately to avoid unnecessary disruptions. Pls ignore this msg if pymt was made. Thanks"
                Dim rs3 As New DataSet
                rs3 = cls00Connection.getDataSetZW88("SELECT phone1,phone2,phone3,phone4 FROM hphire88 WHERE ic_no='" & GetDsValue(RS2, "ic_no") & "" & "'")
                If RowCount(rs3) > 0 Then
                    phone1 = GetDsValue(rs3, "phone1")
                    phone2 = GetDsValue(rs3, "phone2")
                    phone3 = GetDsValue(rs3, "phone3")
                    phone4 = GetDsValue(rs3, "phone4")
                End If
                rs3.Clear() : rs3.Dispose()
                If cls00Regional.CheckMobileNumber(phone4) Then
                    If cls07SMSServer.pInsertSMS(vpSqlDatabaseZW, vpCompanyNo, "ZHP-REPO", GetDsValue(RS2, "hp_Ac") & "", "A", "P", Now, Format(Now, "HH:mm"), SMS, phone4, IIf(GSSMSSENTBY = "", vpStaffId, GSSMSSENTBY), Now, Format(Now, "HH:mm"), vppSMSServerDB, vppSMSServerCoNo) = False Then
                        PSmsHirerSend_REPO = False
                    End If
                End If
                If cls00Regional.CheckMobileNumber(phone1) Then
                    If cls07SMSServer.pInsertSMS(vpSqlDatabaseZW, vpCompanyNo, "ZHP-REPO", GetDsValue(RS2, "hp_Ac") & "", "A", "P", Now, Format(Now, "HH:mm"), SMS, phone1, IIf(GSSMSSENTBY = "", vpStaffId, GSSMSSENTBY), Now, Format(Now, "HH:mm"), vppSMSServerDB, vppSMSServerCoNo) = False Then
                        PSmsHirerSend_REPO = False
                    End If
                End If
                If cls00Regional.CheckMobileNumber(phone2) Then
                    If cls07SMSServer.pInsertSMS(vpSqlDatabaseZW, vpCompanyNo, "ZHP-REPO", GetDsValue(RS2, "hp_Ac") & "", "A", "P", Now, Format(Now, "HH:mm"), SMS, phone2, IIf(GSSMSSENTBY = "", vpStaffId, GSSMSSENTBY), Now, Format(Now, "HH:mm"), vppSMSServerDB, vppSMSServerCoNo) = False Then
                        PSmsHirerSend_REPO = False
                    End If
                End If
                If cls00Regional.CheckMobileNumber(phone3) Then
                    If cls07SMSServer.pInsertSMS(vpSqlDatabaseZW, vpCompanyNo, "ZHP-REPO", GetDsValue(RS2, "hp_Ac") & "", "A", "P", Now, Format(Now, "HH:mm"), SMS, phone3, IIf(GSSMSSENTBY = "", vpStaffId, GSSMSSENTBY), Now, Format(Now, "HH:mm"), vppSMSServerDB, vppSMSServerCoNo) = False Then
                        PSmsHirerSend_REPO = False
                    End If
                End If

            End If
        End If
        RS2.Clear() : RS2.Dispose()
    End Function

    Public Sub VHP01_ZWAddCharges_Update(ByVal PSmodule As String, ByVal PSrefType As String, ByVal PSCostCode As String, _
   ByVal PSrecvDate As String, ByVal PSvoucherNumber As String, ByVal PSitemCode As String, ByVal PNappliedBase As Double, _
   ByVal PSdescription As String, ByVal PSsource As String, ByVal PSsourceModule As String, ByVal PScode As Long, _
   ByVal PSaction As String, ByVal PSentryDt As String, ByVal PSentryStaff As String, ByVal REVNO As String, ByVal PTransType As String)
        Dim LSsql As String, LRsHPVEHI88 As New DataSet, LSfeeType As String = ""

        If PSaction = "U" Then 'UPDATE
            'LSsql = "SELECT Rev FROM HPVEHI88 WHERE Reg_No = '" & cls00Regional.String_Filter(PSCostCode) & "' "
            'LRsHPVEHI88 = cls00Connection.getDataSetZW88(LSsql)

            LSsql = "INSERT INTO ZWAddCharges(Module, KeyRefNo, Reg_No, Rev, TransDate, TransRef, " _
                  & "TransType, ACostType, Amount, Description, Entry_Dt, Entry_Staff, Source, " _
                  & "SourceModule, SourceSqlCode) "
            LSsql = LSsql & "VALUES('" & PSmodule & "', '" & cls00Regional.String_Filter(PSrefType) & "', '" _
                  & cls00Regional.String_Filter(PSCostCode) & "', '" & cls00Regional.String_Filter(REVNO) & "" & "', " _
                  & "CONVERT(SMALLDATETIME, '" & PSrecvDate & "', 103), '" _
                  & cls00Regional.String_Filter(PSvoucherNumber) & "', '" & PTransType & "', '" & PSitemCode & "', " _
                  & -Val(PNappliedBase) & ", '" & cls00Regional.String_Filter(PSdescription) & "', " & PSentryDt & ", '" _
                  & PSentryStaff & "', '" & PSsource & "', '" & PSsourceModule & "', " & PScode & ") "
            cls00Connection.UpdateDataZW(LSsql)
        Else 'REVERSE
            LSsql = "DELETE FROM ZWAddCharges WHERE TransRef = '" & cls00Regional.String_Filter(PSvoucherNumber) & "' "
            cls00Connection.UpdateDataZW(LSsql)
        End If

        '240608 1701 ST200806-000136 Update FeeType(REPO, STOR, REPR etc) Balance
        Select Case PSitemCode
            Case "REPO" 'REPOSSESSION FEE
                LSfeeType = "Repo_Fee"
            Case "STOR" 'STORAGE FEE
                LSfeeType = "StoreFee"
            Case "DISB" 'DISBURSEMENT FEE
                LSfeeType = "DisbFee"
            Case "TRAN" 'TRANSACTION FEE
                LSfeeType = "TransFee"
            Case "REPR" 'REPAIR FEE
                LSfeeType = "RepairFee"
            Case "LEGA" 'LEGAL FEE
                LSfeeType = "LegalFee"
            Case "MIIN" 'INSURANCE FEE
                LSfeeType = "InsurFee"
            Case "MISC" 'MISCELLANEOUS FEE
                LSfeeType = "MiscFee"
            Case "CDSV" 'CARD SERVICE CHARGES
                LSfeeType = "CardFee"
            Case "KNFE" 'KNOCKING FEE
                LSfeeType = "KnockFee"
            Case "OTH1" 'OTHER CHARGES 1 - USER DEFINE
                LSfeeType = "Oth1Fee"
            Case "OTH2" 'OTHER CHARGES 2 - USER DEFINE
                LSfeeType = "Oth2Fee"
            Case "OTH3" 'OTHER CHARGES 3 - USER DEFINE
                LSfeeType = "Oth3Fee"
                '[/Paulim] 13022009 1137 ST200902-000022
            Case "DPDP"
                LSfeeType = "DOWNDEP" '[Paulim/] ST200902-000022
        End Select

        LSsql = "UPDATE HPMAST01 SET " & LSfeeType & " = (SELECT SUM(-Amount) FROM ZWAddCharges " _
              & "WHERE KeyRefNo = '" & cls00Regional.String_Filter(PSrefType) & "' " _
              & "AND ACostType = '" & PSitemCode & "' AND ISNULL(TRANSTYPE,'')<>'SUPP' ),KFFrom='ZS',KFTo='ZS' WHERE HP_AC = '" & cls00Regional.String_Filter(PSrefType) & "' "
        cls00Connection.UpdateDataZW(LSsql) '[ANDREW/]
    End Sub
    'finish
    Public Sub pDeleteFromAddCharges(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal I As Integer)
        Try
            Dim hp_ac As String, vouchernumber As String
            vouchernumber = GetDsValue(pDsHeader, "VoucherNumber")
            hp_ac = GetDsValue(pDsDetail, "RefType", I)
            'update value to m02RecvDet_HPTran
            Dim dsAddCharges As DataSet
            dsAddCharges = cls00Connection.getDataSetZW("select * from ZWAddCharges where TransType = 'RECV' and KeyRefNo = '" & cls00Regional.String_Filter(hp_ac) & "' and TransRef = '" & cls00Regional.String_Filter(vouchernumber) & "'")
            For I = 0 To RowCount(dsAddCharges) - 1
                Dim sqlUpdate As String
                sqlUpdate = "update m02RecvDet_HPTran set [" & GetDsValue(dsAddCharges, "ACostType", I).Trim() & "] = " & Val(GetDsValue(dsAddCharges, "Amount", I)) * -1 & " where vouchernumber = '" & cls00Regional.String_Filter(vouchernumber) & "' "
                cls00Connection.UpdateData(sqlUpdate)
            Next

            dsAddCharges.Clear()
            dsAddCharges.Dispose()
            'check if addcharges exists
            Dim dsAddChrgs As DataSet = cls00Connection.getDataSetZW("Select * from ZWAddCharges where KeyRefNo = '" & cls00Regional.String_Filter(hp_ac) & "' and TransRef = '" & cls00Regional.String_Filter(vouchernumber) & "' ")
            If RowCount(dsAddChrgs) <= 0 Then Exit Sub
            cls00Connection.UpdateDataZW("delete from ZWAddCharges where KeyRefNo = '" & cls00Regional.String_Filter(hp_ac) & "' and TransRef = '" & cls00Regional.String_Filter(vouchernumber) & "'")

        Catch ex As Exception
            cls07Maintain.ErrorLog_Insert("HP", 0, ex.Message, "pDeleteFromAddCharges", GetDsValue(pDsDetail, "RefType", I))
            Throw ex
        End Try
    End Sub

    Public Sub PINSERTHPACEVENT(ByVal updtcode As String, ByVal UPDTDATE As String, ByVal UPDTBY As String, ByVal amount As Double, ByVal REMARKS As String, ByVal UPDTMOD As String, ByVal UPDREF As String, ByVal UPDTKEYREF As String, ByVal UPDTSUBREF As String, ByVal eventdate As String)
        Dim insertStr As String
        If eventdate = "12:00:00 AM" Then
            Exit Sub
        End If
        Dim vUPDTDATE As String = " null "
        If IsDate(UPDTDATE) Then
            vUPDTDATE = " convert(datetime,'" & CDate(UPDTDATE) & "',103) "
        End If
        Dim veventdate As String = " null "
        If IsDate(eventdate) Then
            veventdate = " convert(datetime,'" & CDate(eventdate) & "',103) "
        End If

        insertStr = " Insert into HPACEVENT01(UPDTCODE,UPDTDATE,UPDTBY,AMOUNT,REMARKS,UPDTMOD,UPDREF,UPDTKEYREF,UPDTSUBREF,EVENTDATE,entrystaff,entrydate,lastaddeditstaff,lastaddeditDate)values" & _
            "('" & Strings.Left(cls00Regional.String_Filter(updtcode), 6) & "', " & _
            "" & vUPDTDATE & ", " & _
            "'" & Strings.Left(cls00Regional.String_Filter(UPDTBY), 10) & "', " & _
            "'" & CDbl(amount) & "', " & _
            "'" & Strings.Left(cls00Regional.String_Filter(REMARKS), 500) & "', " & _
            "'" & Strings.Left(cls00Regional.String_Filter(UPDTMOD), 4) & "', " & _
            "'" & Strings.Left(cls00Regional.String_Filter(UPDREF), 25) & "', " & _
            "'" & Strings.Left(cls00Regional.String_Filter(UPDTKEYREF), 25) & "', " & _
            "'" & Strings.Left(cls00Regional.String_Filter(UPDTSUBREF), 25) & "'," & _
            "" & veventdate & ",'" & vpStaffId & "',convert(datetime,'" & Now.Date & "',103),'" & vpStaffId & "',convert(datetime,'" & Now.Date & "',103))"

        cls00Connection.UpdateDataZW(insertStr)
    End Sub

#Region "For HP ADJU SCREEN [RECALCULATE MASTER ACCORDING TO TRANX] BUTTON USE"
    'finish
    Public Sub RecalMasterAccordingToTranx(ByVal vhp_ac As String, ByVal Mess As Boolean, Optional ByVal pPrompt As Boolean = True)
        Dim MRtemp As New DataSet
        Dim LIinsnumb, LIinspaid As Integer
        If Mess = False Then
            If MsgBox("This will update hp master data according to transactions, like total instalment amount received," _
                    & "no of instalment received." & Chr(13) & "Do you want to proceed?", vbYesNo + vbQuestion, "Recalculation") = vbNo Then
                Exit Sub
            End If
        End If

        If pPrompt Then
            Dim f00Prompt As New f00Prompt
            f00Prompt.btnNo.Visible = False
            f00Prompt.btnYes.Visible = False
            f00Prompt.lblDesc.Visible = True
            f00Prompt.lblDesc.Text = "Calculating..."
            ' if some data missing in middle, can not proceed
            f00Prompt.Refresh()

            MRtemp = PSelectRecordTemp(vhp_ac)

            With MRtemp
                If RowCount(MRtemp) > 0 Then
                    LIinsnumb = Val(GetDsValue(MRtemp, "tinsnumb"))
                    LIinspaid = Val(GetDsValue(MRtemp, "tinspaid"))
                End If
            End With
            f00Prompt.lblDesc.Text = "Updating..."
            f00Prompt.Refresh()

            If PUpdateRecordMast1(vhp_ac, MRtemp, LIinsnumb) Then
            End If
            f00Prompt.Close()
            f00Prompt.Dispose()
            MRtemp.Clear()
            Dim MRmastf As New DataSet
            If Mess = False Then
                MsgBox("HP Master data is updated.", vbInformation)
            End If
        Else
            MRtemp = PSelectRecordTemp(vhp_ac)

            With MRtemp
                If RowCount(MRtemp) > 0 Then
                    LIinsnumb = Val(GetDsValue(MRtemp, "tinsnumb"))
                    LIinspaid = Val(GetDsValue(MRtemp, "tinspaid"))
                End If
            End With

            If PUpdateRecordMast1(vhp_ac, MRtemp, LIinsnumb) Then
            End If

            MRtemp.Clear()
        End If
    End Sub
    'finish
    Private Function PSelectRecordTemp(ByVal vhp_ac As String) As DataSet
        Dim rsResult As New DataSet
        Dim MSSql As String
        MSSql = "SELECT SUM(instamt) as Tinstamt,SUM(insnumb) AS Tinsnumb," _
            & "SUM(lte_pd) AS Tlte_pd,SUM(post_pd) AS Tpost_pd," _
            & "MAX(inspaid) AS Tinspaid,MAX(rec_dt) AS Trec_dt," _
            & "SUM(isnull(lte_due,0)+isnull(AddnLateSvcChg,0)-isnull(lte_pd,0)) AS Tbal_lte,SUM(inst_due-instamt) AS Tbal_ins," _
            & "SUM(post_due-post_pd) AS Tbal_post,SUM(fla_ppd) AS Tfla_ppd," _
            & "SUM(fla_ipd) AS Tfla_ipd,SUM(r78_ppd) AS Tr78_ppd," _
            & "SUM(r78_ipd) AS Tr78_ipd FROM hptran01 WHERE (bounce<>'*' or " _
            & "bounce is null) AND hp_ac='" & vhp_ac & "'"
        rsResult = cls00Connection.getDataSetZW(MSSql)
        PSelectRecordTemp = rsResult
    End Function
    'finish
    Private Function PSelectRecordMast(ByVal vhp_ac As String) As DataSet
        Dim rsResult As New DataSet
        Dim MSSql As String
        MSSql = "SELECT hp_ac,reg_no,rev,ic_no,due_1st,ins_day,tot_ltepd,no_inspd,no_ins,nxt_insdt,bal_lte,cash_pr,dpay,interest,tot_inspd,rebate,bal_ins,FST_INS,INS_AMT,LST_INS,Type FROM hpmast01 WHERE hp_ac='" & vhp_ac & "'"
        rsResult = cls00Connection.getDataSetZW(MSSql)
        PSelectRecordMast = rsResult
    End Function
    'finish
    Private Function PUpdateRecordMast1(ByVal vhp_ac As String, ByVal MRtemp As DataSet, ByVal LIinsnumb As Integer) As Boolean

        Call cls07Maintain.EventLog_Insert(vpStaffId, "HPMAST", vhp_ac, "RECAL", Now, 0, 0, 0, 0, "BEFORE RECALCULATE: " & cls00Common.pGetFiledValue("hpmast01", "nxt_insdt", "hp_ac", vhp_ac, vpConnStrZW), 0)

        PUpdateRecordMast1 = False
        Dim LDnxt_insdt As Date, MRmastf As New DataSet, strInsdt As String = ""
        MRmastf = PSelectRecordMast(vhp_ac)
        If MRmastf.Tables(0).Rows.Count > 0 Then '[jiancheng] 20130405 ST201304-043
            If IsDate(GetDsValue(MRmastf, "due_1st")) Then
                LDnxt_insdt = cls05ZWheels.P0calday(GetDsValue(MRmastf, "due_1st"), LIinsnumb, IIf(Val(GetDsValue(MRmastf, "ins_day")) = 0, 1, Val(GetDsValue(MRmastf, "ins_day"))))
                strInsdt = ",nxt_insdt=CONVERT(DATETIME,'" & LDnxt_insdt & "',103)"
            End If
        End If
        Dim MSSql As String
        If RowCount(MRtemp) = 0 Then
            MSSql = "UPDATE hpmast01 SET tot_inspd=0,tot_ltepd=0,tot_postpd=0,no_inspd=0," _
               & "lst_insdt=null,bal_lte=0,bal_ins=0,bal_post=0,tot_flappd=0,tot_flaipd=0," _
               & "tot_r78ppd=0,tot_r78ipd=0,ac_status='O',lte_status='O',set_dt=NULL,set_type=' '," _
               & "set_amt=0,set_amtpd=0,profloss=0,setlte_pd=0,rebate_mth=0,rebate=0,comm_pd=0," _
               & "admin_pd=0,misc_pd=0"
        Else
            MSSql = "UPDATE hpmast01 SET tot_inspd=" & Val(GetDsValue(MRtemp, "tinstamt")) & ",tot_ltepd=" & Val(GetDsValue(MRtemp, "tlte_pd")) & ",tot_postpd=" & Val(GetDsValue(MRtemp, "tpost_pd")) & ",no_inspd=" & Val(GetDsValue(MRtemp, "tinsnumb")) & "," _
               & "lst_insdt=" & IIf(IsDate(GetDsValue(MRtemp, "trec_dt")), " convert(datetime,'" & GetDsValue(MRtemp, "trec_dt") & "',103) ", " null ") & ",bal_lte=" & Val(GetDsValue(MRtemp, "tbal_lte")) & ",bal_ins=" & Val(GetDsValue(MRtemp, "tbal_ins")) & "-ISNULL(rebate,0),bal_post=" & Val(GetDsValue(MRtemp, "tbal_post")) & ",tot_flappd=" & Val(GetDsValue(MRtemp, "tfla_ppd")) & ",tot_flaipd=" & Val(GetDsValue(MRtemp, "tfla_ipd")) & "," _
               & "tot_r78ppd=" & Val(GetDsValue(MRtemp, "tr78_ppd")) & ",tot_r78ipd=" & Val(GetDsValue(MRtemp, "tr78_ipd"))

        End If
        MSSql = MSSql & strInsdt & " WHERE hp_ac='" & vhp_ac & "'" '[jiancheng] 20130405 ST201304-043
        'ac_status='O',lte_status='O',set_dt=NULL,,set_type=' 'set_amt=0,set_amtpd=0,profloss=0,rebate_mth=0,rebate=0,,comm_pd=0,admin_pd=0,misc_pd=0,setlte_pd=0
        If cls00Connection.UpdateDataZW(MSSql) = False Then Exit Function
        cls00Connection.UpdateDataZW("UPDATE hpmast01 SET nxt_insdt=null WHERE hp_ac='" & vhp_ac & "' and no_inspd=No_ins")
        cls00Connection.UpdateDataZW("UPDATE hpmast01 SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "' WHERE hp_ac='" & vhp_ac & "'")

        Call cls07Maintain.EventLog_Insert(vpStaffId, "HPMAST", vhp_ac, "RECAL", Now, 0, 0, 0, 0, "AFTER RECALCULATE: " & cls00Common.pGetFiledValue("hpmast01", "nxt_insdt", "hp_ac", vhp_ac, vpConnStrZW), 0)
        PUpdateRecordMast1 = True
    End Function
#End Region

#Region "For HP ADJU SCREEN [RECALCULATE BALANCE OF TRANSACTIONS] BUTTON USE"
    'finish
    Public Sub RecalculateBalanceOfTransaction(ByVal vhp_ac As String, ByVal MESS As Boolean, Optional pPrompt As Boolean = True)
        Dim LNbalance, LNinstamt As Double
        Dim LNinst_due As Double, LNfst_ins As Double, LNins_amt As Double, LNlst_ins As Double
        Dim LNinspaid As Integer, LNTEMPPD As Double
        If MESS = False Then
            If MsgBox("This will recalculate balance amount of these transactions according to instalment amount." & Chr(13) & "Do you want to proceed?", vbYesNo + vbQuestion, "Recalculation") = vbNo Then
                Exit Sub
            End If
        End If

        If pPrompt Then
            Dim f00Prompt As New f00Prompt
            f00Prompt.btnNo.Visible = False
            f00Prompt.btnYes.Visible = False
            f00Prompt.lblDesc.Visible = True
            f00Prompt.lblDesc.Text = "Calculating..."
            f00Prompt.Refresh()
        End If

        Dim dsmast As New DataSet
        dsmast = PSelectRecordMast(vhp_ac)
        Dim MNbal_hire As Double
        MNbal_hire = Val(GetDsValue(dsmast, "cash_pr")) - Val(GetDsValue(dsmast, "Dpay")) + Val(GetDsValue(dsmast, "interest"))

        Dim DSTRANS As New DataSet
        DSTRANS = cls00Connection.getDataSetZW("SELECT hp_ac,rec_no,journal_no,due_dt,rec_dt,insnumb,inspaid,lte_due,lte_pd,instamt,cash_pd,chq_pd,chq_no,balance,fla_ppd,fla_ipd,r78_ppd,r78_ipd,bounce,inst_due,pay_type,AddBackInt, Rebate FROM hptran01 " _
            & "WHERE hp_ac = '" & vhp_ac & "' " & "ORDER BY rec_dt,rec_no")
        LNbalance = MNbal_hire
        If RowCount(dsmast) <= 0 Then Exit Sub
        LNfst_ins = Val(GetDsValue(dsmast, "fst_ins"))
        LNins_amt = Val(GetDsValue(dsmast, "ins_amt"))
        LNlst_ins = Val(GetDsValue(dsmast, "lst_ins"))
        LNTEMPPD = 0

        For a = 0 To RowCount(DSTRANS) - 1
            LNinspaid = Val(GetDsValue(DSTRANS, "inspaid", a))
            LNinst_due = 0
            If LNinspaid = Val(GetDsValue(dsmast, "no_ins")) And LNinspaid <> 0 Then
                LNinst_due = LNfst_ins + (LNins_amt * (LNinspaid - 2)) + LNlst_ins - LNTEMPPD
            ElseIf LNinspaid <> Val(GetDsValue(dsmast, "no_ins")) And LNinspaid <> 0 Then
                LNinst_due = LNfst_ins + (LNins_amt * (LNinspaid - 1)) - LNTEMPPD
            End If
            LNTEMPPD = LNTEMPPD + LNinst_due
            LNinstamt = Val(GetDsValue(DSTRANS, "instamt", a))
            If GetDsValue(DSTRANS, "pay_type", a) = "IN" Or GetDsValue(DSTRANS, "pay_type", a) = "" Or GetDsValue(DSTRANS, "pay_type", a) = "I" Or GetDsValue(DSTRANS, "pay_type", a) = " " Then
                LNbalance = LNbalance - LNinstamt - Val(GetDsValue(DSTRANS, "AddBackInt", a))
            Else
                LNbalance = LNbalance - LNinstamt - Val(GetDsValue(DSTRANS, "Rebate", a)) + Val(GetDsValue(DSTRANS, "AddBackInt", a))
            End If
            '.Edit
            Dim MSrec_no As String = GetDsValue(DSTRANS, "rec_no", a)

            Dim vDsAddChgsPd As New DataSet, vAddChgsPd As Double = 0
            Select Case UCase(GetDsValue(dsmast, "TYPE"))
                Case "ML"
                    vDsAddChgsPd = cls00Connection.getDataSetZW("select sum(amount) as amt from ZWAddCharges  where Module='MLIN' and KeyRefNo='" & cls00Regional.String_Filter(vhp_ac) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(DSTRANS, "journal_no", a)) & "' and TransType='RECV'  ")
                Case Else
                    vDsAddChgsPd = cls00Connection.getDataSetZW("select sum(amount) as amt from ZWAddCharges  where Module='HPHI' and KeyRefNo='" & cls00Regional.String_Filter(vhp_ac) & "'  and TransRef='" & cls00Regional.String_Filter(GetDsValue(DSTRANS, "journal_no", a)) & "' and TransType='RECV'  ")
            End Select

            vAddChgsPd = -Val(GetDsValue(vDsAddChgsPd, "amt"))
            vDsAddChgsPd.Clear() : vDsAddChgsPd.Dispose()

            Call PUpdateRecordTran1(LNbalance, LNinst_due, MSrec_no, vAddChgsPd)
        Next a
        ''DBEngine.Idle dbRefreshCache
        If MESS = False Then MsgBox("Balance amount of these transactions is updated.", vbInformation)
    End Sub
    'finish
    Private Function PUpdateRecordTran1(ByVal LNbalance As Double, ByVal LNinst_due As Double, ByVal MSrec_no As String, ByVal vAddChgsPd As Double) As Boolean
        PUpdateRecordTran1 = False
        Dim MSSql As String
        MSSql = "UPDATE hptran01 SET balance=" & LNbalance & ",inst_due=" & LNinst_due & ",AddChgsPd=" & vAddChgsPd & " WHERE rec_no='" & cls00Regional.String_Filter(MSrec_no) & "'"
        If cls00Connection.UpdateDataZW(MSSql) = False Then Exit Function
        PUpdateRecordTran1 = True
    End Function
#End Region

#Region "For HP ADJU SCREEN [RECALCULATE INST.DUE] BUTTON USE"
    'finish
    Public Sub RecalculateInstDue(ByVal vHp_ac As String, ByVal mess As Boolean)
        Dim rs As New DataSet
        rs = cls00Connection.getDataSetZW("select Fst_ins,Ins_amt,Lst_ins,No_ins from hpmast01 where hp_ac='" & cls00Regional.String_Filter(Trim(vHp_ac)) & "'")
        If RowCount(rs) <= 0 Then Exit Sub
        Dim First As Double, InsAmt As Double, Last As Double, NoInst As Double
        First = Val(GetDsValue(rs, "fst_ins"))
        InsAmt = Val(GetDsValue(rs, "ins_amt"))
        Last = Val(GetDsValue(rs, "lst_ins"))
        NoInst = Val(GetDsValue(rs, "no_ins"))
        Dim RST As New DataSet
        With RST
            RST = cls00Connection.getDataSetZW("SELECT code,due_dt,rec_dt,rec_no,inspaid,insnumb,cash_pd,chq_pd,balance,instamt,chq_no,bankin_dt," _
                    & "lte_pd,lte_due,bounce,fla_ppd,fla_ipd,r78_ppd,r78_ipd,inst_due,journal_no,RevReason ,AddChgsPd ,Remark FROM hptran01 WHERE hp_ac = '" _
                    & Trim(vHp_ac) & "'" & " ORDER BY rec_dt,rec_no")
        End With
        If RowCount(RST) <= 0 Then Exit Sub

        For a = 0 To RowCount(RST) - 1
            Dim inst_due As Double = Val(GetDsValue(RST, "inst_due", a))
            Select Case True
                Case Val(GetDsValue(RST, "inspaid", a)) = 1 Or Val(GetDsValue(RST, "inspaid", a)) = 0
                    inst_due = First + (InsAmt * (Val(GetDsValue(RST, "insnumb", a)) - 1))

                Case Val(GetDsValue(RST, "inspaid", a)) = NoInst Or Val(GetDsValue(RST, "inspaid", a)) - Val(GetDsValue(RST, "insnumb", a)) = NoInst
                    If Val(GetDsValue(RST, "insnumb", a)) < 0 Then
                        inst_due = -1 * (Last + (InsAmt * (Math.Abs(Val(GetDsValue(RST, "insnumb", a))) - 1)))
                    ElseIf Val(GetDsValue(RST, "insnumb", a)) = 0 Then
                        inst_due = Last + (Last * (Val(GetDsValue(RST, "insnumb", a)) - 1))
                    Else
                        inst_due = Last + (InsAmt * (Val(GetDsValue(RST, "insnumb", a)) - 1))
                    End If
                Case Val(GetDsValue(RST, "inspaid", a)) > 1 And Val(GetDsValue(RST, "inspaid", a)) < NoInst
                    inst_due = (InsAmt * Val(GetDsValue(RST, "insnumb", a)))

            End Select
            cls00Connection.UpdateDataZW("update hptran01 set inst_due=" & inst_due & " where code=" & GetDsValue(RST, "code", a))
        Next a
        RST.Clear()
        rs.Clear()
        If mess = False Then MsgBox("Recalculate Done!")
    End Sub
#End Region

#Region "For HP master F5 SCREEN [RECALCULATE R78] GRID BUTTON USE"
    Public Sub Recalculate_R78INT_R78PRIN_Of_Transaction(ByVal vHp_ac As String, ByVal SqlCode As String, ByVal PayType As String, Optional ByVal VoucherNumber As String = "")
        If vHp_ac = "" Then Exit Sub
        If SqlCode = "" Then Exit Sub

        Using dsHP As DataSet = cls00Connection.getDataSetZW("SELECT * FROM HPMast01 WHERE HP_AC='" & cls00Regional.String_Filter(vHp_ac) & "'")
            If RowCount(dsHP) > 0 Then

                Dim ttlInsNo As Decimal = Val(GetDsValue(dsHP, "No_ins"))
                Dim loanAmt As Decimal = Val(GetDsValue(dsHP, "cash_pr")) - Val(GetDsValue(dsHP, "Dpay"))
                Dim ttlInterest As Decimal = Val(GetDsValue(dsHP, "Interest"))

                Using dsTrans As DataSet = cls00Connection.getDataSetZW("SELECT * FROM HPTran01 WHERE HP_AC='" & cls00Regional.String_Filter(vHp_ac) & "' AND Code=" & Val(SqlCode))
                    If RowCount(dsTrans) > 0 Then
                        Dim instAmt As Decimal = Val(GetDsValue(dsTrans, "InstAmt"))
                        Dim insPaid As Decimal = Val(GetDsValue(dsTrans, "InsPaid"))
                        Dim insNumb As Decimal = Val(GetDsValue(dsTrans, "InsNumb"))
                        Dim currPaid As Decimal = Val(GetDsValue(dsTrans, "Cash_PD"))
                        If currPaid = 0 Then currPaid = Val(GetDsValue(dsTrans, "CHQ_PD"))
                        Dim chequeNo As String = GetDsValue(dsTrans, "CHQ_NO")

                        If IsReturnCheque(currPaid, chequeNo) AndAlso chequeNo.Length > 2 Then
                            Dim origChequeNo As String = Strings.Left(chequeNo, chequeNo.Length - 2)
                            Using dsCount As DataSet = cls00Connection.getDataSetZW("SELECT 1 FROM HPTran01 WHERE HP_AC='" & cls00Regional.String_Filter(vHp_ac) & "' AND CHQ_NO='" & cls00Regional.String_Filter(origChequeNo) & "'")
                                If RowCount(dsCount) > 1 Then
                                    Using dsOrigTrans As DataSet = cls00Connection.getDataSetZW("
                                        SELECT TOP 1 R78_IPD, R78_PPD, FLA_IPD, FLA_PPD FROM HPTran01 WHERE HP_AC='" & cls00Regional.String_Filter(vHp_ac) & "' 
                                            AND REC_DT<=CONVERT(DATE, '" & GetDsValue(dsTrans, "REC_DT") & "', 103) 
                                            AND CODE<>" & SqlCode & " AND CHQ_NO NOT LIKE '%-R' AND InstAmt=" & instAmt & "*-1
                                            ORDER BY REC_DT DESC, JOURNAL_NO DESC")
                                        If RowCount(dsOrigTrans) > 0 Then
                                            cls00Connection.UpdateDataZW("UPDATE HPTran01 SET 
                                            R78_IPD=" & Val(GetDsValue(dsOrigTrans, "R78_IPD")) & "*-1, R78_PPD=" & Val(GetDsValue(dsOrigTrans, "R78_PPD")) & "*-1,
                                            FLA_IPD=" & Val(GetDsValue(dsOrigTrans, "FLA_IPD")) & "*-1, FLA_PPD=" & Val(GetDsValue(dsOrigTrans, "FLA_PPD")) & "*-1 WHERE CODE=" & SqlCode)
                                        End If
                                    End Using
                                Else
                                    Using dsOrigTrans As DataSet = cls00Connection.getDataSetZW("SELECT R78_IPD, R78_PPD, FLA_IPD, FLA_PPD FROM HPTran01 WHERE HP_AC='" & cls00Regional.String_Filter(vHp_ac) & "' AND CHQ_NO='" & cls00Regional.String_Filter(origChequeNo) & "'")
                                        If RowCount(dsOrigTrans) > 0 Then
                                            cls00Connection.UpdateDataZW("UPDATE HPTran01 SET 
                                            R78_IPD=" & Val(GetDsValue(dsOrigTrans, "R78_IPD")) & "*-1, R78_PPD=" & Val(GetDsValue(dsOrigTrans, "R78_PPD")) & "*-1,
                                            FLA_IPD=" & Val(GetDsValue(dsOrigTrans, "FLA_IPD")) & "*-1, FLA_PPD=" & Val(GetDsValue(dsOrigTrans, "FLA_PPD")) & "*-1 WHERE CODE=" & SqlCode)
                                        End If
                                    End Using
                                End If
                            End Using
                        Else
                            Dim flaIPD As Decimal = 0, flaPPD As Decimal = 0
                            Dim r78IPD As Decimal = 0, r78PPD As Decimal = 0
                            If insNumb = 0 Then
                                flaIPD = Math.Round(ttlInterest / (loanAmt + ttlInterest) * instAmt, 4)
                                flaPPD = instAmt - flaIPD

                                cls00Connection.UpdateDataZW("UPDATE HPTran01 SET R78_IPD=0, R78_PPD=" & instAmt & ", FLA_IPD=" & flaIPD & ", FLA_PPD=" & flaPPD & " WHERE CODE=" & SqlCode)
                            Else
                                If PayType.Equals("SE") Then
                                    Using dsTransSummary As DataSet = cls00Connection.getDataSetZW("
                                        SELECT 
                                            SUM(R78_IPD) AS R78_IPD, SUM(R78_PPD) AS R78_PPD, SUM(FLA_IPD) AS FLA_IPD, SUM(FLA_PPD) AS FLA_PPD 
                                        FROM HPTran01 WHERE HP_AC='" & cls00Regional.String_Filter(vHp_ac) & "' AND PAY_TYPE<>'SE'")
                                        If RowCount(dsTransSummary) > 0 Then
                                            flaIPD = ttlInterest - Val(GetDsValue(dsTransSummary, "FLA_IPD")) - Val(GetDsValue(dsTrans, "Rebate"))
                                            flaPPD = instAmt - flaIPD

                                            r78IPD = ttlInterest - Val(GetDsValue(dsTransSummary, "R78_IPD")) - Val(GetDsValue(dsTrans, "Rebate"))
                                            r78PPD = instAmt - r78IPD
                                        End If
                                    End Using
                                Else
                                    flaIPD = Math.Round(ttlInterest / (loanAmt + ttlInterest) * instAmt, 4)
                                    flaPPD = instAmt - flaIPD

                                    r78IPD = Math.Round(ttlInterest * GetR78InterestRate(ttlInsNo, insPaid, insNumb), 2)
                                    r78PPD = instAmt - r78IPD
                                End If

                                cls00Connection.UpdateDataZW("UPDATE HPTran01 SET 
                                        R78_IPD=" & r78IPD & ", R78_PPD=" & r78PPD & ", FLA_IPD=" & flaIPD & ", FLA_PPD=" & flaPPD & " WHERE CODE=" & SqlCode)
                            End If
                        End If
                    End If
                End Using
            End If
        End Using
    End Sub
    'finish
    Public Sub Recalculate_r78int_r78prin_of_Transaction_For_HP(ByVal vHp_ac As String) 'Got Problem
        If vHp_ac = "" Then Exit Sub
        Dim dstrans As New DataSet
        dstrans = cls00Connection.getDataSetZW("SELECT * FROM hptran01  WHERE hp_ac = '" & vHp_ac & "'" & " ORDER BY rec_dt,rec_no")
        If RowCount(dstrans) <= 0 Then Exit Sub
        For A = 0 To RowCount(dstrans) - 1
            Call Recalculate_R78INT_R78PRIN_Of_Transaction(vHp_ac, GetDsValue(dstrans, "Code", A), GetDsValue(dstrans, "PAY_TYPE", A), GetDsValue(dstrans, "journal_no", A))
        Next A
        dstrans.Clear()
        dstrans.Dispose()
    End Sub
#End Region

#Region "FOR HP MASTER MAIN SCREEN [RECALCULATE ARREARS] BUTTON USE"
    Public Sub Recalculate_Arrears_Hpmast01(ByVal vHp_ac As String, ByVal vByDate As String)
        If vHp_ac = "" Or IsDate(vByDate) = False Then Exit Sub

        Dim MSreg_no As String, MSic_no As String, MNcash_pr As Double, MNdpay As Double, MNloan As Double, MNinterest As Double
        Dim MNbal_hire As Double, MNtot_inspd As Double, MNtot_ltepd As Double, MNtot_postpd As Double, MNbal_os As Double
        Dim MNbal_ins As Double, MNbal_lte As Double, MNbal_post As Double, MNtot_bal As Double, MIno_ins As Double, MIno_inspd As Double
        Dim MDnxt_insdt As Date, MDlst_insdt As Date, MDagmt_dt As Date, MNfst_ins As Double, MNins_amt As Double, MNlst_ins As Double
        Dim MSmortgage As String, MSact As String, MSfinance As String, MSpaytype As String, MIins_day As Integer
        Dim MNlte_pct As Double, MNfee As Double, LNfee As Double, MSpdchq_no As String, MNpdchq_amt As Double, MBpdchq_dtNull As Boolean
        Dim MDpdchq_dt As Date, MDrec_dt As Date = CDate(vByDate), MImthpay As Integer, MNinst_due As Double, MNlte_due As Double, MNAddnLateSvcChg As Double
        Dim vREPO_FEE As Double, vstorefee As Double, vTRANSFEE As Double, vDISBFEE As Double, vREPAIRFEE As Double, vLEGALFEE As Double, vinsurfee As Double, vMISCFEE As Double, vCARDFEE As Double, vKNOCKFEE As Double, vOTH1FEE As Double, vOTH2FEE As Double, vDOWNDEP As Double
        Dim DsHp As New DataSet
        DsHp = cls00Connection.getDataSetZW("select * from hpmast01 where hp_ac='" & cls00Regional.String_Filter(vHp_ac) & "'")

        vREPO_FEE = Val(GetDsValue(DsHp, "REPO_FEE"))
        vstorefee = Val(GetDsValue(DsHp, "storefee"))
        vTRANSFEE = Val(GetDsValue(DsHp, "TRANSFEE"))
        vDISBFEE = Val(GetDsValue(DsHp, "DISBFEE"))
        vREPAIRFEE = Val(GetDsValue(DsHp, "REPAIRFEE"))
        vLEGALFEE = Val(GetDsValue(DsHp, "LEGALFEE"))
        vinsurfee = Val(GetDsValue(DsHp, "insurfee"))
        vMISCFEE = Val(GetDsValue(DsHp, "MISCFEE"))
        vCARDFEE = Val(GetDsValue(DsHp, "CARDFEE"))
        vKNOCKFEE = Val(GetDsValue(DsHp, "KNOCKFEE"))
        vOTH1FEE = Val(GetDsValue(DsHp, "OTH1FEE"))
        vOTH2FEE = Val(GetDsValue(DsHp, "OTH2FEE"))
        vDOWNDEP = Val(GetDsValue(DsHp, "DOWNDEP"))
        MSreg_no = GetDsValue(DsHp, "reg_no")
        MSic_no = GetDsValue(DsHp, "ic_no")
        MNcash_pr = Val(GetDsValue(DsHp, "cash_pr"))
        MNdpay = Val(GetDsValue(DsHp, "Dpay"))
        MNloan = MNcash_pr - MNdpay
        MNinterest = Val(GetDsValue(DsHp, "interest"))
        MNbal_hire = MNloan + MNinterest
        MNtot_inspd = Val(GetDsValue(DsHp, "tot_inspd"))
        MNtot_ltepd = Val(GetDsValue(DsHp, "tot_ltepd"))
        MNtot_postpd = Val(GetDsValue(DsHp, "tot_postpd"))
        MNbal_os = MNbal_hire - MNtot_inspd
        MNbal_ins = Val(GetDsValue(DsHp, "bal_ins"))
        MNbal_lte = Val(GetDsValue(DsHp, "bal_lte"))
        MNbal_post = Val(GetDsValue(DsHp, "bal_post"))
        MNtot_bal = MNbal_os + MNbal_lte
        MIno_ins = Val(GetDsValue(DsHp, "no_ins"))
        MIno_inspd = Val(GetDsValue(DsHp, "no_inspd"))
        If IsDate(GetDsValue(DsHp, "nxt_insdt")) Then
            MDnxt_insdt = GetDsValue(DsHp, "nxt_insdt")
        End If
        If IsDate(GetDsValue(DsHp, "lst_insdt")) Then
            MDlst_insdt = GetDsValue(DsHp, "lst_insdt")
        End If
        If IsDate(GetDsValue(DsHp, "Agmt_Dt")) Then
            MDagmt_dt = GetDsValue(DsHp, "Agmt_Dt")
        End If

        MNfst_ins = Val(GetDsValue(DsHp, "fst_ins"))
        MNins_amt = Val(GetDsValue(DsHp, "ins_amt"))
        MNlst_ins = Val(GetDsValue(DsHp, "lst_ins"))
        MSmortgage = GetDsValue(DsHp, "mortgage")
        MSact = GetDsValue(DsHp, "act")
        MSfinance = GetDsValue(DsHp, "finance")
        MSpaytype = GetDsValue(DsHp, "paytype")
        MIins_day = Val(GetDsValue(DsHp, "ins_day"))
        MNlte_pct = IIf(Val(GetDsValue(DsHp, "ZRecLateInt")) = 0 Or GetDsValue(DsHp, "ZRecLateInt") = "", cls05ZWheels.P0rate(MSfinance, MSmortgage, MSact, MDnxt_insdt), Val(GetDsValue(DsHp, "ZRecLateInt")))
        MNfee = Val(GetDsValue(DsHp, "remind_fee"))
        LNfee = Val(GetDsValue(DsHp, "sc4_fee"))
        MNfee = IIf(LNfee > MNfee, LNfee, MNfee)
        LNfee = Val(GetDsValue(DsHp, "sc5_fee"))
        MNfee = IIf(LNfee > MNfee, LNfee, MNfee)

        MSpdchq_no = GetDsValue(DsHp, "pdchq_no")
        MNpdchq_amt = Val(GetDsValue(DsHp, "pdchq_amt"))
        MBpdchq_dtNull = True

        If IsDate(GetDsValue(DsHp, "pdchq_dt")) Then
            MBpdchq_dtNull = False
            MDpdchq_dt = GetDsValue(DsHp, "pdchq_dt")
        End If
        '
        'txtbal_lte1.Text = MNbal_lte  ' total o/s lte chrgs

        Dim ArrearDate As Date = CDate(vByDate), ArrearMonths As Integer, ArrearInstAmt As Double, ArrearOSInst As Double, ArrearTot_pay As Double


        Dim x1, x2 As Integer
        ' show no. of instalement due mimthpay
        x1 = MIno_ins - MIno_inspd
        x2 = Year(MDrec_dt) * 12 + Month(MDrec_dt) - Year(MDnxt_insdt) * 12 - Month(MDnxt_insdt)
        x2 = IIf(MDrec_dt.Day >= MDnxt_insdt.Day, x2 + 1, x2)
        MImthpay = IIf(x2 <= x1, x2, x1)
        MImthpay = IIf(MImthpay > 0, MImthpay, 0)
        ArrearMonths = MImthpay

        '---- show instalement due amount
        ' mninst_due now is based on receive date to calculate due amt
        ' later will store: the actual instalment amount due this time
        ' based on the number of inst received, so then get the bal_ins
        MNinst_due = 0
        If MImthpay > 0 Then
            If MSpaytype = "F" And MIno_inspd = 0 Then
                MNinst_due = MNfst_ins + (MImthpay - 1) * MNins_amt
            Else
                If MSpaytype = "N" And MImthpay + MIno_inspd = MIno_ins Then
                    MNinst_due = MNlst_ins + (MImthpay - 1) * MNins_amt
                Else
                    MNinst_due = MImthpay * MNins_amt
                End If
            End If
        End If
        MNinst_due = MNinst_due + MNbal_ins
        ArrearInstAmt = MNinst_due

        '---- calculate late charges
        Dim MIinsMth As Decimal = 0
        If DateDiff(DateInterval.Day, MDnxt_insdt, MDrec_dt) > GIduedays Then
            MNlte_due = cls05ZWheels.P0due_lte(MImthpay, MDrec_dt, MDnxt_insdt,
                        MNfst_ins, MNins_amt, MNlst_ins,
                        MNlte_pct, MIins_day, MIno_inspd, MIno_ins, vHp_ac, MIinsMth)
            MNlte_due = MNlte_due
        Else
            MNlte_due = 0
        End If

        If MNlte_due > 0 OrElse (GSCalcAddnLateSvcChgIndividually AndAlso MIinsMth > 0) Then
            MNAddnLateSvcChg = Val(GetDsValue(DsHp, "AddnLateChrg"))
        Else
            MNAddnLateSvcChg = 0
        End If

        Dim AdditionalCharges As Double = Val(vREPO_FEE) + Val(vstorefee) + Val(vTRANSFEE) + Val(vDISBFEE) + Val(vREPAIRFEE) + Val(vLEGALFEE) + _
                Val(vinsurfee) + Val(vMISCFEE) + Val(vCARDFEE) + Val(vKNOCKFEE) + Val(vOTH1FEE) + Val(vOTH2FEE) + Val(vDOWNDEP)
        'MNlte_due + MNbal_lte
        'Othercharges = MNfee
        'MNinst_due + MNlte_due + MNbal_lte + MNfee + AdditionalCharges + MNAddnLateSvcChg
        'MNbal_lte
        'MNlte_due
        'MNAddnLateSvcChg
        'outstandingLate = MNlte_due + MNbal_lte
        ArrearOSInst = MNlte_due + MNbal_lte
        ArrearTot_pay = MNinst_due + MNlte_due + MNbal_lte

        cls00Connection.UpdateDataZW("update HPMAST01 set ArrearDate=convert(datetime,'" & ArrearDate & "',103),ArrearMonths=" & ArrearMonths & ",ArrearInstAmt=" & ArrearInstAmt & ",ArrearOSInst=" & ArrearOSInst & ",ArrearTot_pay=" & ArrearTot_pay & " where hp_ac='" & cls00Regional.String_Filter(vHp_ac) & "'")
        DsHp.Clear()
        DsHp.Dispose()
    End Sub
#End Region

    'finish
    Public Sub VHP01_HPLNREL01_UPDATE(ByVal vAction As String, ByVal HP_AC As String, ByVal SUBCODE As String, ByVal SOURCE As String, ByVal SALESMAN As String, ByVal JOURNALNO As String, ByVal JOURNALDATE As Date, ByVal VALUE As Double, ByVal GST_TYPE As String, ByVal GST_RATE As Double, ByVal GST_AMT As Double, ByVal AMOUNT As Double, ByVal DESCRIPTION As String, Optional ByVal SubClass As String = "")
        Try
            Dim vRsStr As String
            If vAction = "R" Then
                vRsStr = "DELETE FROM HPLNREL01 WHERE JOURNALNO = '" & JOURNALNO & "' AND SOURCE = '" & SOURCE & "' "
            Else

                vRsStr = "INSERT INTO HPLNREL01 " &
                           "(HP_AC, " &
                            "SUBCODE, " &
                            "SubClass, " &
                            "SOURCE, " &
                            "SALESMAN, " &
                            "JOURNALNO, " &
                            "JOURNALDATE, " &
                            "VALUE, " &
                            "GST_TYPE, " &
                            "GST_RATE, " &
                            "GST_AMT, " &
                            "AMOUNT, " &
                            "DESCRIPTION, " &
                            "ENTRYSTAFF, " &
                            "ENTRYDATE, " &
                            "lastaddeditstaff, " &
                            "lastaddeditdate) VALUES "

                If (SOURCE = "RECV" AndAlso SUBCODE = "HPLN") OrElse (SOURCE = "PAYV" AndAlso SUBCODE = "BDLN") Then
                    If SubClass.Trim = "" Then
                        VALUE = VALUE * -1
                        GST_AMT = GST_AMT * -1
                        AMOUNT = AMOUNT * -1
                    End If
                End If

                vRsStr = vRsStr & "( '" & cls00Regional.String_Filter(HP_AC) & "" & "'," &
                                  " '" & cls00Regional.String_Filter(SUBCODE) & "' , " &
                                   " '" & cls00Regional.String_Filter(SubClass) & "' , " &
                                  " '" & cls00Regional.String_Filter(SOURCE) & "" & "'," &
                                    " '" & cls00Regional.String_Filter(SALESMAN) & "'," &
                                     " '" & cls00Regional.String_Filter(JOURNALNO) & "'," &
                                  " CONVERT(DATETIME, '" & JOURNALDATE & "', 103) ," &
                                   " " & cls00Regional.String_Filter(VALUE) & "," &
                                    " '" & cls00Regional.String_Filter(GST_TYPE) & "'," &
                                      " " & cls00Regional.String_Filter(GST_RATE) & "," &
                                      " " & cls00Regional.String_Filter(GST_AMT) & "," &
                                        " " & cls00Regional.String_Filter(AMOUNT) & "," &
                                          " '" & cls00Regional.String_Filter(DESCRIPTION) & "','" & vpStaffId & "',CONVERT(DATETIME,'" & Now.Date & "',103),'" & vpStaffId & "',CONVERT(DATETIME,'" & Now.Date & "',103) )"
            End If

            If cls00Connection.UpdateDataZW(vRsStr) = False Then
                Throw New Exception("insert into transaction error !")
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Function GetHPTotPayable(ByVal pHP_AC As String) As Decimal
        GetHPTotPayable = 0

        Dim dsHP As DataSet = cls00Connection.getDataSetZW("SELECT HP_AC, Reg_No, Rev, IC_NO, Nxt_insdt FROM HPMast01 WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
        If RowCount(dsHP) > 0 Then
            Dim f05HPInstEdit As New f05HPInstEdit
            f05HPInstEdit.setEventAction("ADD")
            f05HPInstEdit.setvEventReferenceComeFrom("HPINSTVIEW")
            f05HPInstEdit.setvEventReferenceHP_AC(pHP_AC)
            If IsDate(GetDsValue(dsHP, "Nxt_insdt")) Then
                If GetDsValue(dsHP, "Nxt_insdt") > Now.Date Then
                    f05HPInstEdit.setvRecvDate(GetDsValue(dsHP, "Nxt_insdt"))
                End If
            End If
            f05HPInstEdit.vIsPrompt = False
            f05HPInstEdit.pFormLoad()
            f05HPInstEdit.pGetInstAmount()

            GetHPTotPayable = Format2Value(f05HPInstEdit.txtTotalAmtRecv.Text)

            f05HPInstEdit.Close()
            f05HPInstEdit.Dispose()
        End If

        dsHP.Clear()
        dsHP.Dispose()

    End Function

    Public Sub m05HPPostDatedCheque_RecvUpdate(ByVal pCode As Decimal, ByVal pRecvNo As String, ByVal pAction As String)
        If pAction = "U" Then
            cls00Connection.UpdateDataZW("UPDATE GDPDCQ01 SET RecvNo='" & cls00Regional.String_Filter(pRecvNo) & "' WHERE Entry=" & pCode)
        End If
    End Sub

    Public Sub InsertLateChargeAmendmentLog(ByVal hp_ac As String, ByVal journal_No As String, ByVal origLteDue As Decimal, ByVal currLteDue As Decimal, ByVal origAddnLateSvcChg As Decimal, ByVal currAddnLateSvcChg As Decimal, Optional ByVal pReason As String = "")
        If origLteDue = currLteDue And origAddnLateSvcChg = currAddnLateSvcChg Then Exit Sub
        Dim sql = "select 1 From HPLateChargeLog01 where  HP_AC='" & hp_ac & "' and Journal_no = '" & journal_No & "' and Lte_Due_Before=" & origLteDue & " and Lte_Due_After=" & currLteDue & " and AddnLateSvcChg_Before=" & origAddnLateSvcChg & " and AddnLateSvcChg_After=" & currAddnLateSvcChg & " "
        Dim check_ds = cls00Connection.getDataSetZW(sql)
        If RowCount(check_ds) > 0 Then Exit Sub
        sql = "insert into HPLateChargeLog01(Reason, HP_AC, Journal_No, Lte_Due_Before, Lte_Due_After, AddnLateSvcChg_Before, AddnLateSvcChg_After, EntryStaff, EntryDate)
                   values ('" & pReason & "','" & hp_ac & "',  '" & journal_No & "', '" & origLteDue & "', '" & currLteDue & "', '" & origAddnLateSvcChg & "', '" & currAddnLateSvcChg & "', '" & vpStaffId & "', '" & Now.ToString("yyyy-MM-dd hh:mm:ss") & "')"
        cls00Connection.UpdateDataZW(sql)
    End Sub

#Region "M02RECVDET_HPTRAN" '[CHENGWENKAI]ST201304-179 1232 25042013
    Public Function M02RECVDET_HPTRAN_INSERT(ByVal VoucherNumber As String, RecvDetSQLCode As String,
                                             LNLateChargesDue As Double, LNbal_lteDue As Double, LNTotalLateChargesOverDue As Double, LNReminderFeeDue As Double, LNSch4FeeDue As Double, LNSch5FeeDue As Double, LNFinalLetterFeeDue As Double, LNWarningLet_feeDue As Double, LNRepoSearchFeeDue As Double, LNFee2ChargesDue As Double, LNTotalLateChargesDue As Double, LNAddnSvcChargesDue As Double, LNGIROFeeDue As Double, LNChqFeeDue As Double, LNTotalAddnSvcChargesDue As Double, LNTotalPayableDue As Double,
                                             LNLateChargesPD As Double, LNbal_ltePD As Double, LNTotalLateChargesOverPD As Double, LNReminderFeePD As Double, LNSch4FeePD As Double, LNSch5FeePD As Double, LNFinalLetterFeePD As Double, LNWarningLet_feePD As Double, LNRepoSearchFeePD As Double, LNFee2ChargesPD As Double, LNTotalLateChargesPD As Double, LNAddnSvcChargesPD As Double, LNGIROFeePD As Double, LNChqFeePD As Double, LNTotalAddnSvcChargesPD As Double, LNTotalPayablePD As Double, Optional vWaiveLte As Double = 0, Optional vWaiveLateService As Double = 0, Optional WaiveYN As Boolean = False) As Boolean
        M02RECVDET_HPTRAN_INSERT = False
        Dim Insert As String = "INSERT INTO M02RECVDET_HPTRAN(VoucherNumber,RecvDetSQLCode, " &
                                            "LateChargesDue,bal_lteDue,TotalLateChargesOverDue,ReminderFeeDue,Sch4FeeDue,Sch5FeeDue,FinalLetterFeeDue,WarningLet_feeDue,RepoSearchFeeDue,Fee2ChargesDue,TotalLateChargesDue,AddnSvcChargesDue,GIROFeeDue,ChqFeeDue,TotalAddnSvcChargesDue,TotalPayableDue," &
                                            "LateChargesPD,bal_ltePD,TotalLateChargesOverPD,ReminderFeePD,Sch4FeePD,Sch5FeePD,FinalLetterFeePD,WarningLet_feePD,RepoSearchFeePD,Fee2ChargesPD,TotalLateChargesPD,AddnSvcChargesPD,GIROFeePD,ChqFeePD,TotalAddnSvcChargesPD,TotalPayablePD," &
                                            "WaiveLte,WaiveLateService,WaiveYN, " &
                                            "ENTRYSTAFF,ENTRYDATE,LASTADDEDITSTAFF,LASTADDEDITDATE) VALUES " &
                                            " ('" & cls00Regional.String_Filter(VoucherNumber) & "'," &
                                            " '" & cls00Regional.String_Filter(RecvDetSQLCode) & "'," &
                                            " '" & LNLateChargesDue & "'," &
                                            " '" & LNbal_lteDue & "'," &
                                            " '" & LNTotalLateChargesOverDue & "'," &
                                            " '" & LNReminderFeeDue & "'," &
                                            " '" & LNSch4FeeDue & "'," &
                                            " '" & LNSch5FeeDue & "'," &
                                            " '" & LNFinalLetterFeeDue & "'," &
                                            " '" & LNWarningLet_feeDue & "'," &
                                            " '" & LNRepoSearchFeeDue & "'," &
                                            " '" & LNFee2ChargesDue & "'," &
                                            " '" & LNTotalLateChargesDue & "'," &
                                            " '" & LNAddnSvcChargesDue & "'," &
                                            " '" & LNGIROFeeDue & "'," &
                                            " '" & LNChqFeeDue & "'," &
                                            " '" & LNTotalAddnSvcChargesDue & "'," &
                                            " '" & LNTotalPayableDue & "'," &
                                            " '" & LNLateChargesPD & "'," &
                                            " '" & LNbal_ltePD & "'," &
                                            " '" & LNTotalLateChargesOverPD & "'," &
                                            " '" & LNReminderFeePD & "'," &
                                            " '" & LNSch4FeePD & "'," &
                                            " '" & LNSch5FeePD & "'," &
                                            " '" & LNFinalLetterFeePD & "'," &
                                            " '" & LNWarningLet_feePD & "'," &
                                            " '" & LNRepoSearchFeePD & "'," &
                                            " '" & LNFee2ChargesPD & "'," &
                                            " '" & LNTotalLateChargesPD & "'," &
                                            " '" & LNAddnSvcChargesPD & "'," &
                                            " '" & LNGIROFeePD & "'," &
                                            " '" & LNChqFeePD & "'," &
                                            " '" & LNTotalAddnSvcChargesPD & "'," &
                                            " '" & LNTotalPayablePD & "'," &
                                            " " & vWaiveLte & "," &
                                            " " & vWaiveLateService & "," &
                                            " " & IIf(WaiveYN = True, 1, 0) & "," &
                                            " '" & cls00Regional.String_Filter(vpStaffId) & "'," &
                                            " CONVERT(DATETIME,'" & Now & "',103) ," &
                                            " '" & cls00Regional.String_Filter(vpStaffId) & "'," &
                                            " CONVERT(DATETIME,'" & Now & "',103) )"
        If cls00Connection.UpdateData(Insert) = False Then
            Exit Function
        End If
        M02RECVDET_HPTRAN_INSERT = True
    End Function

    Public Function M02RECVDET_HPTRAN_Delete(ByVal pCode As String, ByVal pVoucherNumber As String) As Boolean
        M02RECVDET_HPTRAN_Delete = False
        If cls00Connection.UpdateData("DELETE from M02RECVDET_HPTRAN where RecvDetSQLCode='" & pCode & "' and VoucherNumber='" & pVoucherNumber & "' ") = False Then
            Exit Function
        End If
        M02RECVDET_HPTRAN_Delete = True
    End Function

    Public Sub M02RECV_pCheckZWAddCharges(ByVal pVoucherNumber As String)
        Try
            Dim dsRecvDet As DataSet = cls00Connection.getDataSet("select A.* from m02RecvDet A, m02Recv B where A.VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' And A.VoucherNumber=B.VoucherNumber And (B.PostStatus='O' Or B.PostStatus='V') And A.SubCode in ('HPHI','HPHS','HPCS')")
            For i = 0 To RowCount(dsRecvDet) - 1
                cls00Connection.UpdateDataZW("Delete from ZWAddCharges where KeyRefNo = '" & cls00Regional.String_Filter(GetDsValue(dsRecvDet, "RefType", i)) & "' and TransRef = '" & cls00Regional.String_Filter(pVoucherNumber) & "'")
                If GetDsValue(dsRecvDet, "SubCode", i) = "HPHI" Or GetDsValue(dsRecvDet, "SubCode", i) = "HPHS" Then
                    cls05HP.RecalculateBalanceOfTransaction(GetDsValue(dsRecvDet, "RefType", i), True)
                    cls05HP.RecalculateInstDue(GetDsValue(dsRecvDet, "RefType", i), True)
                    cls05HP.RecalMasterAccordingToTranx(GetDsValue(dsRecvDet, "RefType", i), True)
                    cls02Recv.Recal_AddChgs(GetDsValue(dsRecvDet, "RefType", i))
                    If vppSysEventLog = "Y" Then
                        Call cls07Maintain.EventLog_Insert(vpStaffId, "HPADDN", GetDsValue(dsRecvDet, "RefType", i), "AUTO-DEL", Now, 0, 0, 0, "", cls00Regional.String_Filter(pVoucherNumber) & " - VOUCHER VOID!", "")
                    End If
                End If
            Next
        Catch ex As Exception
            MsgBox("<z05HP.M02RECV_pCheckZWAddCharges> " & ex.Message)
            cls07Maintain.ErrorLog_Insert("HP", 0, ex.Message, "M02RECV_pCheckZWAddCharges", pVoucherNumber)
        End Try
    End Sub

    Public Sub M02RECV_pCheckZWTrans01(ByVal pVoucherNumber As String)
        Try
            Dim dsRecvDet As DataSet = cls00Connection.getDataSet("select A.* from m02RecvDet A, m02Recv B where A.VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' And A.VoucherNumber=B.VoucherNumber And (B.PostStatus='O' Or B.PostStatus='V') And A.SubCode in ('HPHI','HPHS')")
            If cls02Recv.pHPHIHPHS_CheckTrans(pVoucherNumber, False) = False Then Exit Sub
            For i = 0 To RowCount(dsRecvDet) - 1
                cls00Connection.UpdateDataZW("Delete from HPTRAN01 where Rec_No = '" & cls00Regional.String_Filter(GetDsValue(dsRecvDet, "Code", i)) & "'")
                If GetDsValue(dsRecvDet, "SubCode", i) = "HPHI" Or GetDsValue(dsRecvDet, "SubCode", i) = "HPHS" Then
                    Call cls02Recv.VHP01_HPMAST01_Update(GetDsValue(dsRecvDet, "RefType", i), GetDsValue(dsRecvDet, "SubCode", i), "R")
                    Call cls02Recv.ReCalculate_Hpmast01_Update(GetDsValue(dsRecvDet, "RefType", i), GetDsValue(dsRecvDet, "SubCode", i))

                    cls05HP.RecalculateBalanceOfTransaction(GetDsValue(dsRecvDet, "RefType", i), True)
                    cls05HP.RecalculateInstDue(GetDsValue(dsRecvDet, "RefType", i), True)
                    cls05HP.RecalMasterAccordingToTranx(GetDsValue(dsRecvDet, "RefType", i), True)
                    cls02Recv.Recal_AddChgs(GetDsValue(dsRecvDet, "RefType", i))
                    If vppSysEventLog = "Y" Then
                        Call cls07Maintain.EventLog_Insert(vpStaffId, "HPTRANS", GetDsValue(dsRecvDet, "RefType", i), "AUTO-DEL", Now, 0, 0, 0, "", cls00Regional.String_Filter(pVoucherNumber) & " - TRANSACTION VOID!", "")
                    End If
                End If
            Next
        Catch ex As Exception
            MsgBox("<z05HP.M02RECV_pCheckZWTrans01> " & ex.Message)
            cls07Maintain.ErrorLog_Insert("HP", 0, ex.Message, "M02RECV_pCheckZWTrans01", pVoucherNumber)
        End Try
    End Sub

    Public Sub M02RECV_pCheckZWAddChargesByHPAc(ByVal pHPAC As String)
        Try
            Dim dsRecvDet As DataSet = cls00Connection.getDataSet("select Distinct A.VoucherNumber from m02RecvDet A, m02Recv B where A.RefType='" & cls00Regional.String_Filter(pHPAC) & "' And A.VoucherNumber=B.VoucherNumber And (B.PostStatus='O' Or B.PostStatus='V') And A.SubCode in ('HPHI','HPHS','HPCS')")
            For i = 0 To RowCount(dsRecvDet) - 1
                M02RECV_pCheckZWAddCharges(GetDsValue(dsRecvDet, "VoucherNumber", i))
            Next
        Catch ex As Exception
            MsgBox("<z05HP.M02RECV_pCheckZWAddCharges> " & ex.Message)
            cls07Maintain.ErrorLog_Insert("HP", 0, ex.Message, "M02RECV_pCheckZWAddChargesByHPAc", pHPAC)
        End Try
    End Sub

    Public Sub M02RECV_pCheckZWTrans01ByHPAc(ByVal pHPAC As String)
        Try
            Dim dsRecvDet As DataSet = cls00Connection.getDataSet("select Distinct A.VoucherNumber from m02RecvDet A, m02Recv B where A.RefType='" & cls00Regional.String_Filter(pHPAC) & "' And A.VoucherNumber=B.VoucherNumber And (B.PostStatus='O' Or B.PostStatus='V') And A.SubCode in ('HPHI','HPHS')")
            For i = 0 To RowCount(dsRecvDet) - 1
                M02RECV_pCheckZWTrans01(GetDsValue(dsRecvDet, "VoucherNumber", i))
            Next
        Catch ex As Exception
            MsgBox("<z05HP.M02RECV_pCheckZWTrans01> " & ex.Message)
            cls07Maintain.ErrorLog_Insert("HP", 0, ex.Message, "M02RECV_pCheckZWTrans01ByHPAc", pHPAC)
        End Try
    End Sub

#End Region

#Region "AMORTIZATION"
    Public Sub m05Amortization_UpdateTrans(ByVal pAction As String, ByVal pModule As String, ByVal pHP_AC As String, ByVal pSubCode As String, ByVal pDocRef As String, ByVal pTransDate As String, ByVal pDebitAmt As Decimal, ByVal pCreditAmt As Decimal)
        Try
            If pAction = "U" Then
                Dim sqlCode As Decimal = cls00Common.InitSqlCode("HPAmortiseT01", "DocRef", "EntryStaff", vpStaffId, vpConnStrZW)

                Dim strSql As String = "UPDATE HPAmortiseT01 SET " &
                                " HP_AC=@txtHP_AC , " &
                                " SubCode=@txtSubCode , " &
                                " DocRef=@txtDocRef , " &
                                " TransDate=@mskTransDate , " &
                                " Module=@txtModule , " &
                                " DebitAmt=@txtDebitAmt , " &
                                " CreditAmt=@txtCreditAmt , " &
                                " BalAmt=@txtBalAmt , " &
                                " EntryStaff=@txtEntryStaff , " &
                                " EntryDate=@mskEntryDate , " &
                                " LastAddEditStaff=@txtLastAddEditStaff , " &
                                " LastAddEditDate=@mskLastAddEditDate  " &
                               " WHERE Code =@Code "

                'Establish Connection
                Dim conn As New SqlConnection(vpConnStrZW)
                conn.Open()

                ' Create SQL Command
                Dim cmdSql As SqlCommand = conn.CreateCommand()
                cmdSql.CommandText = strSql

                Dim dsLength As New DataSet
                dsLength = pGetTableFields("HPAmortiseT01", vpConnStrZW)

                cmdSql.Parameters.Add(New SqlParameter("@txtHP_AC", SqlDbType.NVarChar)).Value = Strings.Left(pHP_AC, pGetFieldLength(dsLength, "HP_AC"))
                cmdSql.Parameters.Add(New SqlParameter("@txtSubCode", SqlDbType.NVarChar)).Value = Strings.Left(pSubCode, pGetFieldLength(dsLength, "SubCode"))
                cmdSql.Parameters.Add(New SqlParameter("@txtDocRef", SqlDbType.NVarChar)).Value = Strings.Left(pDocRef, pGetFieldLength(dsLength, "DocRef"))
                If IsDate(pTransDate) Then
                    cmdSql.Parameters.Add(New SqlParameter("@mskTransDate", SqlDbType.DateTime)).Value = CDate(pTransDate)
                Else
                    cmdSql.Parameters.Add(New SqlParameter("@mskTransDate", SqlDbType.DateTime)).Value = DBNull.Value
                End If
                cmdSql.Parameters.Add(New SqlParameter("@txtModule", SqlDbType.NVarChar)).Value = Strings.Left(pModule, pGetFieldLength(dsLength, "Module"))
                cmdSql.Parameters.Add(New SqlParameter("@txtDebitAmt", SqlDbType.Decimal)).Value = Val(pDebitAmt)
                cmdSql.Parameters.Add(New SqlParameter("@txtCreditAmt", SqlDbType.Decimal)).Value = Val(pCreditAmt)
                cmdSql.Parameters.Add(New SqlParameter("@txtBalAmt", SqlDbType.Decimal)).Value = 0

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

            ElseIf pAction = "R" Then
                cls00Connection.UpdateDataZW("delete from HPAmortiseT01 where Module='" & cls00Regional.String_Filter(pModule) & "' and DocRef='" & cls00Regional.String_Filter(pDocRef) & "'")
            End If

            Call m05Amortization_UpdateBalanceDeferred(pHP_AC)
            Call m05Amortization_UpdateTransBalance(pHP_AC, pSubCode)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m05Amortization_UpdateBalanceDeferred(ByVal pHP_AC As String)
        cls00Connection.UpdateDataZW("UPDATE HPAmortiseM01 Set AdmBalDef=(SELECT (SUM(ISNULL(DebitAmt, 0)) - SUM(ISNULL(CreditAmt, 0))) FROM HPAmortiseT01 WHERE SubCode='HPAA' And HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "') WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
        cls00Connection.UpdateDataZW("UPDATE HPAmortiseM01 Set FinBalDef=(SELECT (SUM(ISNULL(DebitAmt, 0)) - SUM(ISNULL(CreditAmt, 0))) FROM HPAmortiseT01 WHERE SubCode='HPAF' And HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "') WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
        cls00Connection.UpdateDataZW("UPDATE HPAmortiseM01 Set LoanBalDef=(SELECT (SUM(ISNULL(DebitAmt, 0)) - SUM(ISNULL(CreditAmt, 0))) FROM HPAmortiseT01 WHERE SubCode='HPAL' And HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "') WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
    End Sub

    Public Sub m05Amortization_UpdateNextJournalDate(ByVal pSubCode As String, ByVal pJournalDate As String, ByVal pHP_AC As String)
        Try
            If Not IsDate(pJournalDate) Or Not cls05HP.VHP01_HPMAST01_HPAC_Exist(pHP_AC) Then Exit Sub

            Dim pNextJournalDate As Date = CDate(pJournalDate).AddMonths(1)
            Dim pNextJournalDateField = ""

            Select Case pSubCode.ToUpper
                Case "HPAA"
                    pNextJournalDateField = "AdmNextJourDt"
                Case "HPAF"
                    pNextJournalDateField = "FinNextJourDt"
                Case "HPAL"
                    pNextJournalDateField = "LoanNextJourDt"
            End Select

            cls00Connection.UpdateDataZW("UPDATE HPAmortiseM01 SET " & pNextJournalDateField & "=convert(datetime,'" & pNextJournalDate & "',103) WHERE HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "'")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub m05Amortization_UpdateTransBalance(ByVal pHP_AC As String, ByVal pSubCode As String)
        Try
            Dim dsDepositTrans As DataSet = cls00Connection.getDataSetZW("select * from HPAmortiseT01 where HP_AC='" & cls00Regional.String_Filter(pHP_AC) & "' And SubCode='" & cls00Regional.String_Filter(pSubCode) & "' Order By TransDate, Code")
            Dim vBalAmt As Decimal = 0

            For i = 0 To RowCount(dsDepositTrans) - 1
                vBalAmt += Val(GetDsValue(dsDepositTrans, "DebitAmt", i)) - Val(GetDsValue(dsDepositTrans, "CreditAmt", i))
                cls00Connection.UpdateDataZW("update HPAmortiseT01 set BalAmt=" & vBalAmt & " where code=" & Val(GetDsValue(dsDepositTrans, "Code", i)))
            Next

            dsDepositTrans.Clear()
            dsDepositTrans.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m05Amortization_pGenerateJournalVoucherHeader(ByRef pVoucherNumber As String, ByVal pDocDate As String, ByVal pComments As String,
                                                             ByVal docuType As String, ByVal docuID As String, ByVal docuCode As Decimal, ByVal docuSubType As String, ByVal docuSubID As String)
        Dim docDate As Date
        If IsDate(pDocDate) Then
            docDate = CDate(pDocDate)
        Else
            docDate = Now
        End If

        Dim calendarPeriod As String = cls00Regional.Period_Calendar(docDate)
        Dim glPeriod As String = cls00Regional.Period_Accounting(calendarPeriod)
        Dim intSqlCode As Integer = 0
        Using dsJrnv As DataSet = cls00Connection.getDataSet("SELECT VoucherNumber, Code FROM m02Jrnv WHERE DocuType='" & cls00Regional.String_Filter(docuType) & "' AND DocuID='" & cls00Regional.String_Filter(docuID) & "' 
                                                              AND DocuSubType='" & cls00Regional.String_Filter(docuSubType) & "' AND DocuSubID='" & cls00Regional.String_Filter(docuSubID) & "' And PostStatus IN ('V', 'O')")
            If RowCount(dsJrnv) > 0 Then
                pVoucherNumber = GetDsValue(dsJrnv, "VoucherNumber")
                intSqlCode = Val(GetDsValue(dsJrnv, "Code"))
                cls00Connection.UpdateData("DELETE FROM m02JrnvDet WHERE VoucherNumber='" & cls00Regional.String_Filter(GetDsValue(dsJrnv, "VoucherNumber")) & "'")
            Else
                pVoucherNumber = cls00DocControl.DocControl_Add("JV", vppDocWidthJrnv, calendarPeriod)
                intSqlCode = cls02Jrnv.InitSqlCode("m02Jrnv", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            End If
        End Using

        If DBSetNull2Zero("m02Jrnv", "CODE", intSqlCode) = False Then Throw New Exception("SET NUMBERIC ERROR !")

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
                                    " Comments=@txtComments, " &
                                    " Source=@txtSource, " &
                                    " SourceRef=@txtSourceRef, " &
                                    " StaffId=@txtStaffId, " &
                                    " docuType=@docuType, " &
                                    " docuID=@docuID, " &
                                    " docuCode=@docuCode, " &
                                    " docuSubType=@docuSubType, " &
                                    " docuSubID=@docuSubID, " &
                                    " EntryDate=@txtEntryDate , " &
                                    " LastAddEditStaff=@txtLastAddEditStaff, " &
                                    " LastAddEdit=@txtLastAddEdit, " &
                                    " Branch=@vBranch " &
                                    " WHERE CODE =@CODE "

        Try
            'Establish Connection
            Dim conn As New SqlConnection(vpConnStr)
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02Jrnv", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Command Parameters 
            cmdSql.Parameters.Add(New SqlParameter("@txtVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtCalendarPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlPeriod", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtPostStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtGlStatus", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@mskJournalDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtDebitBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vDebitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtCreditBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@vCreditOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDifferenceBase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSource", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtSourceRef", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtStaffId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@docuType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@docuID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@docuCode", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@docuSubType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@docuSubID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtEntryDate", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEdit", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vBranch", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))

            ' Set Parameter Values

            cmdSql.Parameters("@txtVoucherNumber").Value = Strings.Left(pVoucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtCalendarPeriod").Value = Strings.Left(calendarPeriod, pGetFieldLength(dsFieldLength, "CalendarPeriod"))
            cmdSql.Parameters("@txtPostStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "PostStatus"))
            cmdSql.Parameters("@txtGlStatus").Value = Strings.Left("O", pGetFieldLength(dsFieldLength, "GlStatus"))
            cmdSql.Parameters("@mskJournalDate").Value = docDate
            cmdSql.Parameters("@txtGlPeriod").Value = Strings.Left(glPeriod, pGetFieldLength(dsFieldLength, "GlPeriod"))
            cmdSql.Parameters("@txtDebitBase").Value = 0
            cmdSql.Parameters("@txtCreditBase").Value = 0
            cmdSql.Parameters("@txtDifferenceBase").Value = 0
            cmdSql.Parameters("@vDebitOriginal").Value = 0
            cmdSql.Parameters("@vCreditOriginal").Value = 0
            cmdSql.Parameters("@txtComments").Value = Strings.Left(pComments, pGetFieldLength(dsFieldLength, "Comments"))
            cmdSql.Parameters("@txtStaffId").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "StaffId"))
            cmdSql.Parameters("@docuType").Value = Strings.Left(docuType, pGetFieldLength(dsFieldLength, "docuType"))
            cmdSql.Parameters("@docuID").Value = Strings.Left(docuID, pGetFieldLength(dsFieldLength, "docuID"))
            cmdSql.Parameters("@docuCode").Value = docuCode
            cmdSql.Parameters("@docuSubType").Value = Strings.Left(docuSubType, pGetFieldLength(dsFieldLength, "docuSubType"))
            cmdSql.Parameters("@docuSubID").Value = Strings.Left(docuSubID, pGetFieldLength(dsFieldLength, "docuSubID"))
            cmdSql.Parameters("@txtSource").Value = ""
            cmdSql.Parameters("@txtSourceRef").Value = ""
            cmdSql.Parameters("@txtEntryDate").Value = Now
            cmdSql.Parameters("@txtLastAddEditStaff").Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "LastAddEditStaff"))
            cmdSql.Parameters("@txtLastAddEdit").Value = Now
            cmdSql.Parameters("@vBranch").Value = Strings.Left(cls00Regional.Nothing_toString(cls03Staff.Staff_getBranch(vpStaffId)), pGetFieldLength(dsFieldLength, "Branch"))
            cmdSql.Parameters("@code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()

            Call cls00Common.pProcessNullFields("m02Jrnv", vpConnStr, "code=" & intSqlCode)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m05Amortization_pGenerateJournalVoucherDetail(ByVal voucherNumber As String, ByVal subCode As String, ByVal refType As String, ByVal ledger As String, ByVal subLedger As String, ByVal ledgerName As String, _
                                              ByVal originalCurrency As String, ByVal exchangeRate As Decimal, ByVal pCreditBase As Decimal, ByVal pDebitBase As Decimal)
        Dim intSqlCode As Integer = cls02Jrnv.InitSqlCode("m02JrnvDet", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If DBSetNull2Zero("m02JrnvDet", "Code", intSqlCode) = False Then Throw New Exception("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE m02JrnvDet SET " & _
                                    " VoucherNumber =@txtDVoucherNumber, " & _
                                    " sub=@txtDSubCode," & _
                                    " MainRef =@vDMainRefCode  ," & _
                                    " ProspectID =@txtDProspectID  ," & _
                                    " JobOrder =@txtDJobOrder  ," & _
                                    " TrCode =@txtDTrCode  ," & _
                                    " SubCat=@txtDSubCat , " & _
                                    " Subtype=@txtDSubtype, " & _
                                    " SubContractID=@txtDSubContractID, " & _
                                    " ClaimReten=@txtDClaimReten, " & _
                                    " Department =@txtDDepartment  ," & _
                                    " RefType =@txtDRefType, " & _
                                    " LedgerCode=@txtDLedgerCode , " & _
                                    " SubLedgerCode=@txtDSubLedgerCode , " & _
                                    " LedgerName=@txtDLedgerName , " & _
                                    " Description =@txtDDescription, " & _
                                    " Currency=@txtDOriginalCurrency , " & _
                                    " ExchangeRate=@txtDExchangeRate , " & _
                                    " DebitOriginal=@txtDDebitOriginal, " & _
                                    " DebitBase=@txtDDebitBase, " & _
                                    " CreditOriginal=@txtDCreditOriginal, " & _
                                    " CreditBase=@txtDCreditBase, " & _
                                    " CostCode=@txtDCostCode, " & _
                                    " ItemCode=@txtDItemCode, " & _
                                    " UnitMs=@txtDUnitMs, " & _
                                    " Quantity=@txtDQuantity, " & _
                                    " GroupId=@vDGroupId ," & _
                                    " DetailID=@vDDetailID ," & _
                                    " STAFFID=@vSTAFFID ," & _
                                    " ENTRYDATE=@vENTRYDATE ," & _
                                    " LASTADDEDIT=@vLASTADDEDIT ," & _
                                    " LASTADDEDITSTAFF=@vLASTADDEDITSTAFF ," & _
                                    " GrpDetName =@txtDGrpDetName " & _
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02JrnvDet", vpConnStr)

            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()

            cmdSql.CommandText = strSql
            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@txtDVoucherNumber", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDMainRefCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDProspectID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDJobOrder", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDTrCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubCat", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubtype", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubContractID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDClaimReten", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDepartment", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDRefType", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDSubLedgerCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDLedgerName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDescription", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDOriginalCurrency", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDExchangeRate", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDebitOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCreditOriginal", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDDebitbase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCreditbase", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDCOSTCODE", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDItemCode", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDQuantity", SqlDbType.Decimal))
            cmdSql.Parameters.Add(New SqlParameter("@txtDUnitMs", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDGroupId", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vDDetailID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vSTAFFID", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@vENTRYDATE", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLASTADDEDIT", SqlDbType.DateTime))
            cmdSql.Parameters.Add(New SqlParameter("@vLASTADDEDITSTAFF", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@txtDGrpDetName", SqlDbType.NVarChar))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

            ' Set Parameter 
            cmdSql.Parameters("@txtDVoucherNumber").Value = Strings.Left(voucherNumber, pGetFieldLength(dsFieldLength, "VoucherNumber"))
            cmdSql.Parameters("@txtDSubCode").Value = Strings.Left(subCode, pGetFieldLength(dsFieldLength, "sub"))
            cmdSql.Parameters("@vDMainRefCode").Value = ""
            cmdSql.Parameters("@txtDProspectID").Value = ""
            cmdSql.Parameters("@txtDJobOrder").Value = ""
            cmdSql.Parameters("@txtDTrCode").Value = ""
            cmdSql.Parameters("@txtDSubCat").Value = ""
            cmdSql.Parameters("@txtDSubtype").Value = ""
            cmdSql.Parameters("@txtDSubContractID").Value = ""
            cmdSql.Parameters("@txtDClaimReten").Value = ""
            cmdSql.Parameters("@txtDDepartment").Value = ""
            cmdSql.Parameters("@txtDRefType").Value = Strings.Left(refType, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters("@txtDLedgerCode").Value = Strings.Left(ledger, pGetFieldLength(dsFieldLength, "LedgerCode"))
            cmdSql.Parameters("@txtDSubLedgerCode").Value = Strings.Left(subLedger, pGetFieldLength(dsFieldLength, "SubLedgerCode"))
            cmdSql.Parameters("@txtDLedgerName").Value = Strings.Left(ledgerName, pGetFieldLength(dsFieldLength, "LedgerName"))
            cmdSql.Parameters("@txtDDescription").Value = Strings.Left("Amortization for " & refType, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters("@txtDOriginalCurrency").Value = Strings.Left(originalCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            cmdSql.Parameters("@txtDExchangeRate").Value = CDbl(Format2Value(exchangeRate))
            cmdSql.Parameters("@txtDDebitBase").Value = Val(pDebitBase)
            cmdSql.Parameters("@txtDDebitOriginal").Value = Val(pDebitBase)
            cmdSql.Parameters("@txtDCreditBase").Value = Val(pCreditBase)
            cmdSql.Parameters("@txtDCreditOriginal").Value = Val(pCreditBase)
            cmdSql.Parameters("@txtDCOSTCODE").Value = ""
            cmdSql.Parameters("@txtDItemCode").Value = ""
            cmdSql.Parameters("@txtDQuantity").Value = 1
            cmdSql.Parameters("@txtDUnitMs").Value = ""
            cmdSql.Parameters("@vDGroupId").Value = ""
            cmdSql.Parameters("@vDDetailID").Value = ""
            cmdSql.Parameters("@vSTAFFID").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "STAFFID"))
            cmdSql.Parameters("@vENTRYDATE").Value = Now
            cmdSql.Parameters("@vLASTADDEDIT").Value = Now
            cmdSql.Parameters("@vLASTADDEDITSTAFF").Value = Strings.Left(cls00Regional.Nothing_toString(vpStaffId), pGetFieldLength(dsFieldLength, "LASTADDEDITSTAFF"))
            cmdSql.Parameters("@txtDGrpDetName").Value = ""
            cmdSql.Parameters("@Code").Value = intSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()

            Call cls00Common.pProcessNullFields("m02JrnvDet", vpConnStr, "code=" & intSqlCode)

        Catch ex As Exception
            Throw ex
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Public Sub m05Amortization_ReverseAP(ByVal pVoucherNumber As String)
        cls00Connection.UpdateDataZW("UPDATE HPAmortiseM01 SET AdmPayNo='' WHERE AdmPayNo = '" & pVoucherNumber & "'  ")
        cls00Connection.UpdateDataZW("UPDATE HPAmortiseM01 SET FinPayNo='' WHERE FinPayNo = '" & pVoucherNumber & "'  ")
        cls00Connection.UpdateDataZW("UPDATE HPAmortiseM01 SET LoanPayNo='' WHERE LoanPayNo = '" & pVoucherNumber & "'  ")
    End Sub

#End Region

#Region "Return Cheque"
    Public Sub PasteNegativeDetail(ByVal pVoucherNumberNew As String, ByVal pVoucherNumber As String)
        If pVoucherNumber = "" Then Exit Sub
        Dim vDsSql As String

        vDsSql = "INSERT INTO m02RecvDet (VoucherNumber,SubCode,MainRefCode,ProspectID,JobOrder,RefType,CostCode,Description,Currency,Department,Quantity,UnitMs,UnitBase,UnitOriginal,ValueBase,ValueOriginal,TaxBase,AppliedBase,AppliedOriginal,ExchangeRate,Gst,GstRate,GstBase,GstOriginal,LedgerCode,LedgerName,ExchangePL,BalanceBase,BalanceOriginal,SubType,ItemCode,Description2,EC,SubLedgerCode,Value1,Value2,Value3,Value4,Value5,Value6,Value7,Comments,Due_Dt,InsNumb,InsNumbDue,InsPaid,Lte_Pct,Lte_Due,Lte_Pd,InstAmt,Balance,fla_ppd,fla_ipd,r78_ppd,r78_ipd,inst_due,InsFrom,InsTo,post_due,post_pd,bal_lte,bal_os,rebload,rebate,othr_chg,set_amt,rebate_mthS,rebate_mth,profLoss,set_Due,bal_ins,Bal_Ins_pd,Part_Ins_pd,GroupID,DetailID,GrpDetName,ADDCHGSPD,AddnLateSvcChg,LU_NextDueDate,ITEMSUBCODE,Sc4_dt,SC4_EXPDT,Repolet_dt,Repo_dt,Sc5_dt,SC5_EXPDT,HPOwnerValue,SourceRefSql,Commission,ProcessFeePct,ProcessFee,AddBackInt,StaffID, EntryDate, LastAddEditStaff, LastAddEdit) " &
            "SELECT '" & cls00Regional.String_Filter(pVoucherNumberNew) & "',SubCode,MainRefCode,ProspectID,JobOrder,RefType,CostCode,Description,Currency,Department,Quantity,UnitMs,-UnitBase,-UnitOriginal,-ValueBase,-ValueOriginal,-TaxBase,-AppliedBase,-AppliedOriginal,ExchangeRate,Gst,GstRate,-GstBase,-GstOriginal,LedgerCode,LedgerName,-ExchangePL,-BalanceBase,-BalanceOriginal,SubType,ItemCode,Description2,EC,SubLedgerCode,-Value1,-Value2,-Value3,-Value4,-Value5,-Value6,-Value7,Comments,Due_Dt,-InsNumb,-InsNumbDue,InsPaid-InsNumb,Lte_Pct,-Lte_Due,-Lte_Pd,-InstAmt,Balance+InstAmt+Rebate,-fla_ppd,-fla_ipd,-r78_ppd,-r78_ipd,-inst_due,InsTo,InsFrom-1,-post_due,-post_pd,-bal_lte,-bal_os,-rebload,-rebate,-othr_chg,-set_amt,-rebate_mthS,rebate_mth,-profLoss,-set_Due,-bal_ins,-Bal_Ins_pd,-Part_Ins_pd,GroupID,DetailID,GrpDetName,-ADDCHGSPD,-AddnLateSvcChg,LU_NextDueDate,'LU-RTNCHQ',Sc4_dt,SC4_EXPDT,Repolet_dt,Repo_dt,Sc5_dt,SC5_EXPDT,HPOwnerValue,CODE,-Commission,-ProcessFeePct,-ProcessFee,-AddBackInt,'" & cls00Regional.String_Filter(vpStaffId) & "',GetDate(),'" & cls00Regional.String_Filter(vpStaffId) & "',GetDate() " &
            "FROM  m02RecvDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "'  AND ISNULL(SubCode,'')='LUMS' "
        If cls00Connection.UpdateData(vDsSql, vpConnStr) = False Then MsgBox("insert error.")

        vDsSql = "INSERT INTO m02RecvDet (VoucherNumber,SubCode,MainRefCode,ProspectID,JobOrder,RefType,CostCode,Description,Currency,Department,Quantity,UnitMs,UnitBase,UnitOriginal,ValueBase,ValueOriginal,TaxBase,AppliedBase,AppliedOriginal,ExchangeRate,Gst,GstRate,GstBase,GstOriginal,LedgerCode,LedgerName,ExchangePL,BalanceBase,BalanceOriginal,SubType,ItemCode,Description2,EC,SubLedgerCode,Value1,Value2,Value3,Value4,Value5,Value6,Value7,Comments,Due_Dt,InsNumb,InsNumbDue,InsPaid,Lte_Pct,Lte_Due,Lte_Pd,InstAmt,Balance,fla_ppd,fla_ipd,r78_ppd,r78_ipd,inst_due,InsFrom,InsTo,post_due,post_pd,bal_lte,bal_os,rebload,rebate,othr_chg,set_amt,rebate_mthS,rebate_mth,profLoss,set_Due,bal_ins,Bal_Ins_pd,Part_Ins_pd,GroupID,DetailID,GrpDetName,ADDCHGSPD,AddnLateSvcChg,LU_NextDueDate,ITEMSUBCODE,Sc4_dt,SC4_EXPDT,Repolet_dt,Repo_dt,Sc5_dt,SC5_EXPDT,HPOwnerValue,SourceRefSql,Commission,ProcessFeePct,ProcessFee,AddBackInt,StaffID, EntryDate, LastAddEditStaff, LastAddEdit) " &
            "SELECT '" & cls00Regional.String_Filter(pVoucherNumberNew) & "',SubCode,MainRefCode,ProspectID,JobOrder,RefType,CostCode,Description,Currency,Department,Quantity,UnitMs,-UnitBase,-UnitOriginal,-ValueBase,-ValueOriginal,-TaxBase,-AppliedBase,-AppliedOriginal,ExchangeRate,Gst,GstRate,-GstBase,-GstOriginal,LedgerCode,LedgerName,-ExchangePL,-BalanceBase,-BalanceOriginal,SubType,ItemCode,Description2,EC,SubLedgerCode,-Value1,-Value2,-Value3,-Value4,-Value5,-Value6,-Value7,Comments,Due_Dt,-InsNumb,-InsNumbDue,InsPaid-InsNumb,Lte_Pct,-Lte_Due,-Lte_Pd,-InstAmt,Balance+InstAmt+Rebate,-fla_ppd,-fla_ipd,-r78_ppd,-r78_ipd,-inst_due,InsTo,InsFrom-1,-post_due,-post_pd,-bal_lte,-bal_os,-rebload,-rebate,-othr_chg,-set_amt,-rebate_mthS,rebate_mth,-profLoss,-set_Due,-bal_ins,-Bal_Ins_pd,-Part_Ins_pd,GroupID,DetailID,GrpDetName,-ADDCHGSPD,-AddnLateSvcChg,LU_NextDueDate,ITEMSUBCODE,Sc4_dt,SC4_EXPDT,Repolet_dt,Repo_dt,Sc5_dt,SC5_EXPDT,HPOwnerValue,CODE,-Commission,-ProcessFeePct,-ProcessFee,-AddBackInt,'" & cls00Regional.String_Filter(vpStaffId) & "',GetDate(),'" & cls00Regional.String_Filter(vpStaffId) & "',GetDate() " &
            "FROM  m02RecvDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' AND ISNULL(SubCode,'')<>'LUMS' "
        If cls00Connection.UpdateData(vDsSql, vpConnStr) = False Then MsgBox("insert error.")
        pVoucherNumber = ""
    End Sub

    Public Sub PasteNegativeDetail_FOR_HPTran(ByVal pVoucherNumberNew As String, ByVal pVoucherNumber As String)
        If pVoucherNumber = "" Then Exit Sub
        Dim DS As New DataSet
        Dim DsReturn As New DataSet
        DS = cls00Connection.getDataSet("SELECT * FROM m02RecvDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumberNew) & "'  AND (SUBCODE='HPHI' OR SUBCODE='HPHS')  ")
        If RowCount(DS) > 0 Then
            For X = 0 To RowCount(DS) - 1
                Dim Sql As String = "insert into M02RECVDET_HPTRAN (" &
                "VoucherNumber,RecvDetSQLCode,LateChargesDue,ReminderFeeDue,Sch4FeeDue,Sch5FeeDue,FinalLetterFeeDue,Fee2ChargesDue,TotalLateChargesDue,AddnSvcChargesDue,GIROFeeDue,ChqFeeDue,TotalAddnSvcChargesDue,TotalPayableDue,LateChargesPD,ReminderFeePD,Sch4FeePD,Sch5FeePD,FinalLetterFeePD,Fee2ChargesPD,TotalLateChargesPD,AddnSvcChargesPD,GIROFeePD,ChqFeePD,TotalAddnSvcChargesPD,TotalPayablePD,WarningLet_feeDue,WarningLet_feePD,ENTRYSTAFF,ENTRYDATE,LASTADDEDITSTAFF,LASTADDEDITDATE)" &
                "SELECT '" & pVoucherNumberNew & "','" & Val(GetDsValue(DS, "CODE", X)) & "',-LateChargesDue,-ReminderFeeDue,-Sch4FeeDue,-Sch5FeeDue,-FinalLetterFeeDue,-Fee2ChargesDue,-TotalLateChargesDue,-AddnSvcChargesDue," & Val(GSGIROBounceChg) & ", " & Val(GSChqReturnChg) & ",-TotalAddnSvcChargesDue,-TotalPayableDue,-LateChargesPD,-ReminderFeePD,-Sch4FeePD,-Sch5FeePD,-FinalLetterFeePD,-Fee2ChargesPD,-TotalLateChargesPD,-AddnSvcChargesPD," & Val(GSGIROBounceChg) & ", " & Val(GSChqReturnChg) & ",-TotalAddnSvcChargesPD,-TotalPayablePD,-WarningLet_feeDue,-WarningLet_feePD,'" & vpStaffId & "',CONVERT(DATETIME,'" & Now.Date & "',103),'" & vpStaffId & "',CONVERT(DATETIME,'" & Now.Date & "',103)  " &
                "FROM M02RECVDET_HPTRAN WHERE VOUCHERNUMBER='" & pVoucherNumber & "' AND RECVDETSQLCODE='" & Val(GetDsValue(DS, "SourceRefSql", X)) & "'  "
                If cls00Connection.UpdateData(Sql) = False Then
                    MsgBox("INSERT INTO M02RECVDET_HPTRAN ERROR !")
                End If
                If GetDsValue(DS, "SUBCODE", X).ToUpper = "ARIN" And GetDsValue(DS, "RefType", X).Trim <> "" Then
                    Dim Reminder1stDt, Reminder2ndDt, RepoDt As String
                    If IsDate(GetDsValue(DS, "Reminder1stDt", X)) Then
                        Reminder1stDt = "convert(datetime,'" & CDate(GetDsValue(DS, "Reminder1stDt", X)).ToString("dd/MM/yyyy HH:mm") & "',103)"
                    Else
                        Reminder1stDt = "null"
                    End If
                    If IsDate(GetDsValue(DS, "Reminder2ndDt", X)) Then
                        Reminder2ndDt = "convert(datetime,'" & CDate(GetDsValue(DS, "Reminder2ndDt", X)).ToString("dd/MM/yyyy HH:mm") & "',103)"
                    Else
                        Reminder2ndDt = "null"
                    End If
                    If IsDate(GetDsValue(DS, "RepoDt", X)) Then
                        RepoDt = "convert(datetime,'" & CDate(GetDsValue(DS, "RepoDt", X)).ToString("dd/MM/yyyy HH:mm") & "',103)"
                    Else
                        RepoDt = "null"
                    End If
                    cls00Connection.UpdateData("update m21Hire set  Reminder1stDt=" & Reminder1stDt & ", Reminder2ndDt=" & Reminder2ndDt & ", RepoDt=" & RepoDt & " where HireAgmt=N'" & cls00Regional.String_Filter(GetDsValue(DS, "RefType", X)) & "'")
                End If

            Next
        End If
        If RowCount(DS) > 0 Then
            For X = 0 To RowCount(DS) - 1
                Dim Sql2 As String = " INSERT INTO [ZWAddCharges] ([Module], [KeyRefNo], [Reg_no], [Rev], [TransDate], [TransRef],[TransType], [ACostType], [Amount], [Description], [ENTRY_DT], [ENTRY_Staff], [Source],[SourceModule],[STATUS]) " &
                     " SELECT Module,KeyRefNo,Reg_no,Rev,CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(pVoucherNumberNew) & "','RECV',ACostType,-ISNULL(Amount,0),'SYSTEM GENERATE RETURN CHEQUE',CONVERT(DATETIME,'" & Now() & "',103),'" & cls00Regional.String_Filter(vpStaffId) & "','','','O' FROM ZWAddCharges WHERE TransRef='" & cls00Regional.String_Filter(pVoucherNumber) & "' AND KeyRefNo='" & cls00Regional.String_Filter(GetDsValue(DS, "REFTYPE", X)) & "' "
                If cls00Connection.UpdateDataZW(Sql2) = False Then
                    MsgBox("INSERT INTO ZWAddCharges ERROR !")
                End If
            Next
        End If
        DS.Clear()
        DS.Dispose()
    End Sub

    Public Function IsReturnCheque(ByVal totalPaid As Decimal, ByVal chequeNo As String) As Boolean
        Return totalPaid < 0 AndAlso chequeNo.EndsWith("-R")
    End Function

    Public Function GetR78InterestRate(ByVal ttlInstallmentNo As Decimal, ByVal ttlPaid As Decimal, ByVal instNumb As Decimal) As Decimal
        If ttlInstallmentNo = 0 OrElse instNumb = 0 Then
            Return 0
        Else
            Return ((ttlInstallmentNo - ttlPaid + ttlInstallmentNo - ttlPaid + instNumb + 1) * instNumb / 2) / ((1 + ttlInstallmentNo) * ttlInstallmentNo / 2)
        End If
    End Function

#End Region

End Class
