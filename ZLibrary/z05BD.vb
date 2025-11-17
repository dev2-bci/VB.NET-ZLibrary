Public Class z05BD
    'finish
    Public Function InitSqlCode4hpblok01(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode4hpblok01 = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",blockno,finance) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','" & Strings.Left(New Random().Next, 22) & "','" & Strings.Left(New Random().Next, 4) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT CODE FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode4hpblok01 = dsTemp.Tables(0).Rows(0)!CODE.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function InitSqlCode4hpbveh01(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode4hpbveh01 = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",blockno,hp_ac) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "','" & Strings.Left(New Random().Next, 22) & "','" & Strings.Left(New Random().Next, 20) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT CODE FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode4hpbveh01 = dsTemp.Tables(0).Rows(0)!CODE.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function
#Region "HPFI/HPFS"
    'finish
    Sub VHP01_HPBTRN01_UPDATE(ByVal vCHQ_NO As String, ByVal vCHQ_DT As String, _
                  ByVal vVoucher As String, ByVal vBlockNo As String, ByVal vPaymentType As String, _
                  ByVal vJournal_No As String, ByVal vAction As String, ByVal vDue_Dt As String, _
                  ByVal vInsNumb As Double, ByVal vInsPaid As Double, ByVal vLte_Pd As Double, _
                  ByVal vInstAmt As Double, ByVal vBalance As Double, ByVal vTotal As Double, _
                  ByVal vfla_ppd As Double, ByVal vfla_ipd As Double, ByVal vr78_ppd As Double, _
                  ByVal vr78_ipd As Double, ByVal vHP_ac As String, ByVal vover_short As Double, _
                  ByVal vRebate As Double, ByVal vinsFrom As Double, ByVal vinsTo As Double, _
                  ByVal pSubCode As String, ByVal pSqlSource As Long, pSourceModule As String, ByVal vPaymentDate As String, _
                  ByVal vEntrystaff As String, ByVal vEntryDate As String, ByVal vLastAddEditStaff As String, ByVal vLastAddEditDate As String)
        Dim vRsStr As String, vCash_Pd As Double, vChq_Pd As Double
        Dim lSqlStr As String, lPayType As String = ""

        If vAction = "R" Then
            'Calculate Rebate amount for a particular Hp Acc before transaction deleted
            lSqlStr = "UPDATE HPBVEH01 SET Rebate = Rebate - " & _
                      "(SELECT Rebate FROM HPBTRN01 WHERE BlockNo = HPBVEH01.BlockNo " & _
                      "AND Hp_Ac = '" & cls00Regional.String_Filter(vHP_ac) & "' " & _
                      "AND Journal_No = '" & cls00Regional.String_Filter(vVoucher) & "') " & _
                      "WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' " & _
                      "AND Hp_Ac = '" & cls00Regional.String_Filter(vHP_ac) & "' "
            cls00Connection.UpdateDataZW(lSqlStr)   ' --/

            vRsStr = "DELETE FROM HPBTRN01 " & _
                        "WHERE Voucher = '" & vVoucher & "' "
        Else
            vBlockNo = cls00Regional.String_Filter(vBlockNo)
            vVoucher = cls00Regional.String_Filter(vVoucher)
            vJournal_No = cls00Regional.String_Filter(vJournal_No)
            vHP_ac = cls00Regional.String_Filter(vHP_ac)

            If vPaymentType = "CASH" Then
                vCHQ_NO = ""
                vCash_Pd = vTotal
                vChq_Pd = 0
            Else
                vCHQ_NO = cls00Regional.String_Filter(vCHQ_NO)
                vCash_Pd = 0
                vChq_Pd = vTotal
            End If

            If IsDate(vDue_Dt) Then
                vDue_Dt = " CONVERT(DateTime,'" & CDate(vDue_Dt) & "',103) "
            Else
                vDue_Dt = " NULL "
            End If

            If IsDate(vPaymentDate) Then
                vPaymentDate = " CONVERT(DateTime,'" & CDate(vPaymentDate) & "',103) "
            Else
                vPaymentDate = " NULL "
            End If

            If IsDate(vCHQ_DT) Then
                vCHQ_DT = " CONVERT(DateTime,'" & CDate(vCHQ_DT) & "',103) "
                If vPaymentDate = " NULL " Then
                    vPaymentDate = " CONVERT(DateTime,'" & CDate(vCHQ_DT) & "',103) "
                End If
            Else
                vCHQ_DT = " NULL "
            End If

            If IsDate(vEntryDate) Then
                vEntryDate = " CONVERT(DateTime,'" & CDate(vEntryDate) & "',103) "
            Else
                vEntryDate = " NULL "
            End If

            If IsDate(vLastAddEditDate) Then
                vLastAddEditDate = " CONVERT(DateTime,'" & CDate(vLastAddEditDate) & "',103) "
            Else
                vLastAddEditDate = " NULL "
            End If

            If pSubCode = "HPFI" Then
                lPayType = "I"
            ElseIf pSubCode = "HPFS" Then
                lPayType = "S"
            ElseIf pSubCode = "HPFR" Then
                lPayType = "R"
                vCash_Pd = -vCash_Pd
                vChq_Pd = -vChq_Pd
            End If

            vRsStr = "INSERT INTO hpbtrn01 " &
              "(BlockNo, Voucher, VouExt, Journal_No, Due_Dt, Pay_Dt, Pay_Type, InsNumb, InsPaid, " &
              "Lte_Pd, InstAmt, Cash_Pd, Chq_Pd, Chq_No, Balance, Fla_ppd, Fla_ipd, R78_ppd, " &
              "R78_ipd, Hp_Ac, Over_Short, Rebate, InsFrom, InsTo, SqlSource, SourceModule,CHQ_DATE,PaymentType,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate) "
            vRsStr = vRsStr & "VALUES "
            vRsStr = vRsStr & "('" & vBlockNo & "', '" & vVoucher & "', '001', '" & vJournal_No &
              "', " & vDue_Dt & ", " & vPaymentDate & ", '" & lPayType & "', " & vInsNumb & ", " & vInsPaid &
              ", " & vLte_Pd & ", " & vInstAmt & ", " & vCash_Pd & ", " & vChq_Pd &
              ", '" & vCHQ_NO & "', " & vBalance & ", " & vfla_ppd & ", " & vfla_ipd &
              ", " & vr78_ppd & ", " & vr78_ipd & ", '" & vHP_ac & "', " & vover_short &
              ", " & vRebate & ", " & vinsFrom & ", " & vinsTo & ", " & pSqlSource &
              ", '" & pSourceModule & "'," & vCHQ_DT & ",'" & vPaymentType & "','" & vEntrystaff & "'," & vEntryDate & ",'" & vLastAddEditStaff & "'," & vLastAddEditDate & ") "
        End If

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET OpenPayvOverShort=0 WHERE BLOCKNO='" & cls00Regional.String_Filter(vBlockNo) & "'")

        cls00Connection.UpdateDataZW(vRsStr)

        Call VHP01_HPBLOK01_Update(vBlockNo, pSubCode, vAction)
    End Sub
    'finish
    Sub VHP01_HPBLOK01_Update(vBlockNo As String, pSubCode As String, pAction As String)
        'Lst_InsDt remain when its Settlement UPDATE
        If (pSubCode <> "HPFS" And pAction = "U") Or pAction = "R" Then
            cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET Lst_InsDt = (SELECT MAX(Pay_Dt) FROM HPBTRN01 WHERE BlockNo = HPBLOK01.BlockNo) WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' ")

            cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET No_InsPd = 0 WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' AND No_InsPd IS NULL ")
            'Edit SQL Command
            cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET No_InsPd = (SELECT SUM(InsNumb) FROM HPBTRN01 WHERE BlockNo = HPBLOK01.BlockNo AND Pay_Type <> 'S') WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' ")
        End If   ' --/

        Call pRecalculateBLOKInfo(vBlockNo)

        Dim vpRs10BlokSel As New DataSet
        vpRs10BlokSel = cls00Connection.getDataSetZW("SELECT No_CurVeh,Due_1st,ins_day,no_inspd FROM HPBLOK01 WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "'")
        If RowCount(vpRs10BlokSel) > 0 Then
            Dim MDnxt_insdt As Date, lRsHPBVEH01 As New DataSet

            'NOTE: Only Update Tranx for Settlement no need to calculate next installment date
            If Not (pSubCode = "HPFS" And pAction = "U") Then
                'Calculate Next Installment Date by calling VHP88_P0calday
                MDnxt_insdt = cls05ZWheels.VHP88_P0calday(CDate(GetDsValue(vpRs10BlokSel, "Due_1st")), Val(GetDsValue(vpRs10BlokSel, "no_inspd")), IIf(Val(GetDsValue(vpRs10BlokSel, "ins_day")) = 0, 1, Val(GetDsValue(vpRs10BlokSel, "ins_day"))))

                cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET Nxt_InsDt = CONVERT(DateTime, '" & MDnxt_insdt & "', 103) WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' ")
            End If

            cls00Connection.UpdateDataZW("update hpblok01 set No_Curveh =(select count(blockNo) from hpbveh01 where ac_status<>'C' and blockNO=A.blockNo And blockNo='" & cls00Regional.String_Filter(vBlockNo) & "' group by blockNo) from hpblok01 A where blockNo='" & cls00Regional.String_Filter(vBlockNo) & "'")
        End If
    End Sub

    Sub vhp01_HPBLOK01_Close(ByVal vSubCode As String, ByVal vBlockNo As String,
                  ByVal vAc_Status As String, ByVal vSet_dt As String, ByVal vSet_amt As Double,
                  ByVal vRebate_mth As Double, ByVal pAction As String, ByVal pVoucherNum As String,
                  ByVal pHpAcc As String, ByVal pPaymentDt As String)
        vhp01_HPBLOK01_Close(vSubCode, vBlockNo, vAc_Status, vSet_dt, vSet_amt, vRebate_mth, pAction, pVoucherNum, pHpAcc, pPaymentDt, True)
    End Sub

    'finish
    Sub vhp01_HPBLOK01_Close(ByVal vSubCode As String, ByVal vBlockNo As String,
                  ByVal vAc_Status As String, ByVal vSet_dt As String, ByVal vSet_amt As Double,
                  ByVal vRebate_mth As Double, ByVal pAction As String, ByVal pVoucherNum As String,
                  ByVal pHpAcc As String, ByVal pPaymentDt As String, ByVal pPrompt As Boolean)
        Dim lSqlStr As String, lNxtInsAmt As Double
        Dim lRs02HPFS As New DataSet, lRsHPBTRN01 As New DataSet, lRsHPBVEH01 As New DataSet

        If IsDate(vSet_dt) Then
            vSet_dt = " CONVERT(DateTime,'" & CDate(vSet_dt) & "', 103) "
        Else
            vSet_dt = " NULL "
        End If

        If IsDate(pPaymentDt) Then
            pPaymentDt = " CONVERT(DateTime,'" & CDate(pPaymentDt) & "', 103) "
        Else
            pPaymentDt = " NULL "
        End If

        'For UPDATE Action 'Close Block
        lSqlStr = "UPDATE HPBLOK01 SET Ac_Status = '" & vAc_Status & "', NxtIns_Amt = 0, " &
                  "Over_Short = 0, Nxt_InsDt = NULL, Lst_InsDt = " & vSet_dt & ", " &
                  "No_InsPd = No_Ins, Compl_Dt = " & vSet_dt & " " &
                  "WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' " &
                  "AND (Tot_InsPd + Rebate) >= (Loan + Interest) "
        cls00Connection.UpdateDataZW(lSqlStr)

        'For REVERSE Action 'Open Block
        lSqlStr = "UPDATE HPBLOK01 SET Ac_Status = 'O', " &
                  "Compl_Dt = CONVERT(smalldatetime, DateAdd(m, No_Ins - 1, Due_1st), 103) " &
                  "WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' " &
                  "AND (Tot_InsPd + Rebate) < (Loan + Interest) AND No_InsPd < No_Ins "
        cls00Connection.UpdateDataZW(lSqlStr)

        If vSubCode = "HPFS" Then 'SETTLEMENT
            If pAction = "U" Then
                'UPDATE SETTLEMENT TRANSACTION
                'Retrieve records from m02PayvDet Table
                lSqlStr = "SELECT fla_ppd,fla_ipd,r78_ppd,r78_ipd,InsPaid,InstAmt,Rebate FROM m02PayvDet WHERE VoucherNumber = '" & pVoucherNum & "' " &
                          "AND SubCode = '" & vSubCode & "' " &
                          "AND RefType = '" & cls00Regional.String_Filter(vBlockNo) & "' " &
                          "AND CostCode = '" & cls00Regional.String_Filter(pHpAcc) & "' "
                lRs02HPFS = cls00Connection.getDataSet(lSqlStr)

                With lRs02HPFS
                    'UPDATE HPBVEH01 TABLE
                    lSqlStr = "UPDATE HPBVEH01 SET Tot_Flappd = isnull(Tot_Flappd,0) + " & Val(GetDsValue(lRs02HPFS, "fla_ppd")) & ", " &
                      "Tot_Flaipd = isnull(Tot_Flaipd,0) + " & Val(GetDsValue(lRs02HPFS, "fla_ipd")) & ", Tot_R78ppd = isnull(Tot_R78ppd,0) + " & Val(GetDsValue(lRs02HPFS, "r78_ppd")) & ", " &
                      "Tot_R78ipd = isnull(Tot_R78ipd,0) + " & Val(GetDsValue(lRs02HPFS, "r78_ipd")) & ", Ac_Status = '" & vAc_Status & "', " &
                      "No_InsPd = " & Val(GetDsValue(lRs02HPFS, "InsPaid")) & ", Set_Dt = " & pPaymentDt & ", " &
                      "Set_Amt = " & Val(GetDsValue(lRs02HPFS, "InstAmt")) & ", Rebate = " & Val(GetDsValue(lRs02HPFS, "Rebate")) & " " &
                      "FROM HPBVEH01 WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' " &
                      "AND Hp_Ac = '" & cls00Regional.String_Filter(pHpAcc) & "' "
                    cls00Connection.UpdateDataZW(lSqlStr)
                End With
            Else
                'REVERSE SETTLEMENT TRANSACTION
                'Open the status for a particular Hp Acc of a Block
                cls00Connection.UpdateDataZW("UPDATE HPBVEH01 SET Ac_Status = '', Set_Dt = NULL, Set_Amt = 0, Rebate_Mth = 0 " &
                    "WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' AND Hp_Ac = '" & cls00Regional.String_Filter(pHpAcc) & "' ")
                'Update Relevant Fields to 0 Before Calculation for Principle & Interest Amount
                lSqlStr = "UPDATE HPBVEH01 SET No_InsPd = 0, Tot_Flappd = 0, Tot_Flaipd = 0, Tot_R78ppd = 0, Tot_R78ipd = 0 " &
                          "WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' AND Ac_Status <> 'C' "
                cls00Connection.UpdateDataZW(lSqlStr)

                lSqlStr = "SELECT Voucher, Pay_Type,Vouext FROM HPBTRN01 WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' ORDER BY Pay_Dt, InsPaid "
                lRsHPBTRN01 = cls00Connection.getDataSetZW(lSqlStr)

                With lRsHPBTRN01
                    If RowCount(lRsHPBTRN01) > 0 Then
                        For ii = 0 To RowCount(lRsHPBTRN01) - 1
                            'Calculate Principle & Interest Amount for a Transaction
                            Call HPBVEH01_UPDATE_PrinInt(vBlockNo, GetDsValue(lRsHPBTRN01, "Voucher", ii), GetDsValue(lRsHPBTRN01, "Vouext", ii), GetDsValue(lRsHPBTRN01, "Pay_Type", ii), pVoucherNum, pAction)
                        Next ii
                    End If
                End With

                'Calculate Rebate amount for a particular Hp Acc
                'NOTE!!!!!! Cannot calculate Rebate as the Transaction is deleted for that particular VoucherNum !!!!!
                '...... Must calculate before the transaction is deleted .......
                lSqlStr = "UPDATE HPBVEH01 SET Rebate = isnull(Rebate,0) - " &
                          "(SELECT Rebate FROM HPBTRN01 WHERE BlockNo = HPBVEH01.BlockNo AND Hp_Ac = '" & cls00Regional.String_Filter(pHpAcc) & "' AND Journal_No = '" & cls00Regional.String_Filter(pVoucherNum) & "') " &
                          "WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' " &
                          "AND Hp_Ac = '" & cls00Regional.String_Filter(pHpAcc) & "' "
                cls00Connection.UpdateDataZW(lSqlStr)   ' --/
            End If

            cls00Connection.UpdateDataZW("UPDATE HPBVEH01 SET Set_Amt = " & vSet_amt & ", Rebate_Mth = " & vRebate_mth & " WHERE HP_AC = '" & cls00Regional.String_Filter(pHpAcc) & "' AND No_Ins = No_InsPd ")

        Else 'INSTALLMENT
            'Calculate individual Fla & R78 for Prin & Int amount
            If pAction = "U" Then
                'UPDATE INSTALLMENT TRANSACTION

                lSqlStr = "SELECT TOP 1 Voucher, Pay_Type,Vouext FROM HPBTRN01 WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' ORDER BY Pay_Dt DESC, InsPaid DESC "
                lRsHPBTRN01 = cls00Connection.getDataSetZW(lSqlStr)

                'Calculate Principle & Interest Amount
                Call HPBVEH01_UPDATE_PrinInt(vBlockNo, GetDsValue(lRsHPBTRN01, "Voucher"), GetDsValue(lRsHPBTRN01, "Vouext"), GetDsValue(lRsHPBTRN01, "Pay_Type"), pVoucherNum, pAction)
            Else
                'REVERSE INSTALLMENT TRANSACTION

                'Update Relevant Fields to 0 Before Calculation for Principle & Interest Amount
                lSqlStr = "UPDATE HPBVEH01 SET No_InsPd = 0, Tot_Flappd = 0, Tot_Flaipd = 0, Tot_R78ppd = 0, Tot_R78ipd = 0 WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' AND Ac_Status <> 'C' "
                cls00Connection.UpdateDataZW(lSqlStr)

                lSqlStr = "SELECT Voucher, Pay_Type,Vouext FROM HPBTRN01 WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' ORDER BY Pay_Dt, InsPaid "
                lRsHPBTRN01 = cls00Connection.getDataSetZW(lSqlStr)

                With lRsHPBTRN01
                    If RowCount(lRsHPBTRN01) > 0 Then
                        For ii = 0 To RowCount(lRsHPBTRN01) - 1
                            'Calculate Principle & Interest Amount for a Transaction
                            Call HPBVEH01_UPDATE_PrinInt(vBlockNo, GetDsValue(lRsHPBTRN01, "Voucher", ii), GetDsValue(lRsHPBTRN01, "Vouext", ii),
                              GetDsValue(lRsHPBTRN01, "Pay_Type", ii), pVoucherNum, pAction)
                        Next ii
                    End If
                End With
            End If   ' --/
        End If

        'Retrieve records from HPBVEH01 Table for Calculate Next Installment Amount
        lSqlStr = "SELECT Ac_Status,no_inspd,no_ins,fst_ins,lst_ins,ins_amt FROM HPBVEH01 WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' "
        lRsHPBVEH01 = cls00Connection.getDataSetZW(lSqlStr)

        With lRsHPBVEH01
            If RowCount(lRsHPBVEH01) > 0 Then
                'Calculate Next Installment Amount for the Block
                For ii = 0 To RowCount(lRsHPBVEH01) - 1
                    If (GetDsValue(lRsHPBVEH01, "Ac_Status", ii) <> "C" And Val(GetDsValue(lRsHPBVEH01, "no_inspd", ii)) < Val(GetDsValue(lRsHPBVEH01, "no_ins", ii))) Then
                        If Val(GetDsValue(lRsHPBVEH01, "no_inspd", ii)) = 0 Then
                            lNxtInsAmt = lNxtInsAmt + Val(GetDsValue(lRsHPBVEH01, "fst_ins", ii))
                        ElseIf Val(GetDsValue(lRsHPBVEH01, "no_inspd", ii)) + 1 = Val(GetDsValue(lRsHPBVEH01, "no_ins", ii)) Then
                            lNxtInsAmt = lNxtInsAmt + Val(GetDsValue(lRsHPBVEH01, "lst_ins", ii))
                        Else
                            lNxtInsAmt = lNxtInsAmt + Val(GetDsValue(lRsHPBVEH01, "ins_amt", ii))
                        End If
                    End If
                Next ii

                'UPDATE HPBLOK01 TABLE
                'Add in WHERE condition, else coz all Block within this _
                'VoucherNumber will be overwrited
                lSqlStr = "UPDATE HPBLOK01 SET NxtIns_Amt = " & lNxtInsAmt & " WHERE BlockNo = '" & cls00Regional.String_Filter(vBlockNo) & "' "
                cls00Connection.UpdateDataZW(lSqlStr)
            End If
        End With

        Call m05BLOK_Recalculate(vBlockNo, pPrompt)
    End Sub
    'finish''Calculation of Flat Rate & R78 for Principle & Interest amount ,Pass in VoucherNumber into function's parameter
    Public Sub HPBVEH01_UPDATE_PrinInt(pBlockNo As String, pVoucher As String, pVouext As String, pPayType As String, pVoucherNumber As String, pAction As String)
        Dim lRsHPBVEH01 As New DataSet, lRsHPBTRN01 As New DataSet
        Dim lSqlStr As String
        Dim lInsNumb As Integer
        Dim lTotR78ppd As Double, lTotR78ipd As Double
        lTotR78ppd = 0 : lTotR78ipd = 0

        'No recalculate for Principle & Interest amount when the transaction is Settlement type.
        If pPayType = "S" Then Exit Sub

        'Initialise value for Public Variables(GNrndPnt & GIdecPrin)
        'cls05ZWheels.Parameter_Retrieve()

        'SQL Command to retrieve records from HPBVEH01 table for a particular Block No
        lSqlStr = "SELECT BlockNo, Hp_Ac, Ac_Status, Loan, Interest, No_Ins, Fst_Ins, Ins_Amt,Lst_Ins, Tot_Flappd, Tot_Flaipd, Tot_R78ppd, Tot_R78ipd, No_Inspd FROM HPBVEH01 A " & _
                  "WHERE BlockNo = '" & cls00Regional.String_Filter(pBlockNo) & "' AND Ac_Status <> 'C' "
        'Get records of relevant HP Accounts for a particular Block No
        lRsHPBVEH01 = cls00Connection.getDataSetZW(lSqlStr)

        lSqlStr = "SELECT InsNumb FROM HPBTRN01 WHERE BlockNo = '" & cls00Regional.String_Filter(pBlockNo) & "' AND Voucher = '" & pVoucher & "' and Vouext='" & pVouext & "'"
        'Get records for Number of Installment for the latest payment
        lRsHPBTRN01 = cls00Connection.getDataSetZW(lSqlStr)

        With lRsHPBVEH01
            If RowCount(lRsHPBVEH01) > 0 Then
                'For ii = 0 To RowCount(lRsHPBVEH01) - 1
                lInsNumb = Val(GetDsValue(lRsHPBTRN01, "insnumb"))

                Dim arr(120) As Decimal
                PGetNextInstalment(lRsHPBVEH01, lInsNumb, arr, 0)

                'Declare local variables
                Dim lR78ppd As Double, lR78ipd As Double
                'Initialise local variables
                lR78ipd = 0 : lR78ppd = 0

                PCalPrinIntInstall(lRsHPBVEH01, 0, 0, lR78ppd, lR78ipd, arr, lInsNumb)

                'Calculate Total Principle Amount
                lTotR78ppd = lTotR78ppd + lR78ppd
                'Calculate Total Interest Amount
                lTotR78ipd = lTotR78ipd + lR78ipd
                'Next ii

                'Update R78 Interest amt to HPBTRN01 table 'To tally with HPBVEH01 R78 Int amt
                lSqlStr = "UPDATE HPBTRN01 SET R78_ppd = " & lTotR78ppd & ", R78_ipd = " & lTotR78ipd & " WHERE BlockNo = '" & cls00Regional.String_Filter(pBlockNo) & "' " &
                          "AND Voucher = '" & cls00Regional.String_Filter(pVoucher) & "' "
                cls00Connection.UpdateDataZW(lSqlStr)

                lSqlStr = "UPDATE m02PayvDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', R78_ppd = " & lTotR78ppd & ", " _
                        & "R78_ipd = " & lTotR78ipd & " " _
                        & "WHERE SubCode = 'HPFI' AND RefType = '" & cls00Regional.String_Filter(pBlockNo) & "' " _
                        & "AND VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' " '[ANDREW/]
                cls00Connection.UpdateData(lSqlStr)
            End If
        End With
    End Sub      ' --/
    'finish
    Public Function HPBTRN01_IsLastTranx(ByVal pBlockNo As String, ByVal pVoucher As String, ByVal pJournalNo As String) As String
        Dim lSqlStr As String
        Dim lRs10HPBTRN01 As New DataSet

        'Intialise default value
        HPBTRN01_IsLastTranx = ""

        Dim dsTmp As DataSet = cls00Connection.getDataSetZW("select * from HPBTRN01 WHERE BlockNo = '" & cls00Regional.String_Filter(pBlockNo) & "' And Voucher = '" & cls00Regional.String_Filter(pVoucher) & "'")
        If RowCount(dsTmp) > 0 Then
            lSqlStr = "SELECT TOP 1* FROM HPBTRN01 WHERE BlockNo = '" & cls00Regional.String_Filter(pBlockNo) & "' " & _
                        "ORDER BY Pay_Dt DESC, InsPaid DESC "
            lRs10HPBTRN01 = cls00Connection.getDataSetZW(lSqlStr)

            With lRs10HPBTRN01
                If RowCount(lRs10HPBTRN01) > 0 Then
                    If pVoucher = GetDsValue(lRs10HPBTRN01, "Voucher") Or pJournalNo = GetDsValue(lRs10HPBTRN01, "Journal_No") Then
                        'Last Transaction
                        If GetDsValue(lRs10HPBTRN01, "Journal_No") = "" Then
                            'Not Transaction from ZAccount
                            HPBTRN01_IsLastTranx = pVoucher
                        End If
                    Else
                        'Not Last Transaction
                        If GetDsValue(lRs10HPBTRN01, "Journal_No") = "" Then
                            HPBTRN01_IsLastTranx = GetDsValue(lRs10HPBTRN01, "Voucher") & " is from ZWheel"
                        Else
                            HPBTRN01_IsLastTranx = GetDsValue(lRs10HPBTRN01, "Journal_No")
                        End If
                    End If
                End If
            End With
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function ' --/
    'finish
    Public Sub m05BLOK_Recalculate(ByVal vblockno As String, Optional PROMPT As Boolean = False)
        Dim MBflag As Boolean, MSsql As String, MShp_ac As String = ""
        Dim MRbtrnf As New DataSet, MRblokf As New DataSet, MNbal_hireBlok As Decimal, MDnxt_insDt As Date, MRbvehf As New DataSet
        Dim MIins_day As Decimal, MIno_inspd As Decimal, MIno_ins As Decimal, MNtot_inspdBlok As Decimal, MNRebateBlok As Decimal
        Dim MSvoucher As String, MSvouExt As String, MDpay_dt As Date, MDlst_insdt As Date, MNcash_Pd, MNChq_pd, MNlte_pd As Decimal
        Dim MIinsnumb As Integer, MNrebate, MNinstamt As Decimal, MIrebate_mth As Integer, MNapply_amt, MNover_short As Decimal, MNbalance As Decimal
        Dim MNfla_ppd As Decimal, MNfla_ipd As Decimal, MNr78_ppd As Decimal, MNr78_ipd As Decimal, MNappamtV(120) As Decimal, MIno_insVeh As Integer, MNnxtIns_amtVeh As Decimal

        MBflag = PUpdateRecordHPblok01(vblockno)
        If MBflag Then
            MBflag = PUpdateRecordHPbveh01(vblockno)
        End If

        If MBflag Then
            Dim isLastInst As Boolean = False
            MSsql = "SELECT pay_type,hp_ac,Voucher,vouext,pay_dt,Cash_Pd,Chq_Pd,insnumb,rebate,rebate_mth,lte_pd FROM hpbtrn01 WHERE blockno='" & vblockno & "' ORDER BY pay_dt,Voucher"
            MRbtrnf = cls00Connection.getDataSetZW(MSsql)
            If RowCount(MRbtrnf) > 0 Then
                For ii = 0 To RowCount(MRbtrnf) - 1
                    MSsql = "SELECT loan,interest,nxt_insdt,ins_day,no_inspd,no_ins,tot_inspd,rebate,compl_dt,Over_Short,no_curveh from hpblok01 WHERE blockno='" & vblockno & "'"
                    MRblokf = cls00Connection.getDataSetZW(MSsql)
                    MNbal_hireBlok = Val(GetDsValue(MRblokf, "loan")) + Val(GetDsValue(MRblokf, "interest"))
                    If IsDate(GetDsValue(MRblokf, "nxt_insdt")) = True Then
                        MDnxt_insDt = CDate(GetDsValue(MRblokf, "nxt_insdt"))
                    Else
                        isLastInst = True
                    End If

                    MIins_day = Val(GetDsValue(MRblokf, "ins_day"))
                    MIno_inspd = Val(GetDsValue(MRblokf, "no_inspd"))
                    MIno_ins = Val(GetDsValue(MRblokf, "no_ins"))
                    MNtot_inspdBlok = Val(GetDsValue(MRblokf, "tot_inspd"))
                    MNRebateBlok = Val(GetDsValue(MRblokf, "rebate"))

                    If GetDsValue(MRbtrnf, "pay_type", ii) = "I" Then
                        MSsql = "SELECT loan,interest,tot_flappd,tot_flaipd,ac_status,no_inspd,no_ins,fst_ins,lst_ins,ins_amt,tot_r78ppd,tot_r78ipd,hp_ac,BlockNo from hpbveh01 WHERE blockno='" & vblockno & "' AND (AC_STATUS<>'C' OR SET_DT>=CONVERT(DATE, '" & GetDsValue(MRbtrnf, "pay_dt", ii) & "', 103)) "
                    Else
                        MShp_ac = GetDsValue(MRbtrnf, "hp_ac", ii)
                        MSsql = "SELECT loan,interest,tot_flappd,tot_flaipd,ac_status,no_inspd,no_ins,fst_ins,lst_ins,ins_amt,tot_r78ppd,tot_r78ipd,hp_ac,BlockNo from hpbveh01 WHERE blockno='" & vblockno & "' AND hp_ac='" & MShp_ac & "'"
                    End If
                    MRbvehf = cls00Connection.getDataSetZW(MSsql)

                    MSvoucher = GetDsValue(MRbtrnf, "Voucher", ii)
                    MSvouExt = GetDsValue(MRbtrnf, "vouext", ii)

                    If IsDate(GetDsValue(MRbtrnf, "pay_dt", ii)) = True Then
                        MDpay_dt = CDate(GetDsValue(MRbtrnf, "pay_dt", ii))
                    End If

                    If IsDate(GetDsValue(MRbtrnf, "pay_dt")) = True Then
                        MDlst_insdt = CDate(GetDsValue(MRbtrnf, "pay_dt", ii))
                    End If

                    MNcash_Pd = Val(GetDsValue(MRbtrnf, "Cash_Pd", ii))
                    MNChq_pd = Val(GetDsValue(MRbtrnf, "Chq_Pd", ii))
                    If GetDsValue(MRbtrnf, "pay_type", ii) = "I" Then
                        MIinsnumb = Val(GetDsValue(MRbtrnf, "insnumb", ii))
                        MNrebate = 0
                        MIrebate_mth = 0
                        Call PGetNextInstalment(MRbvehf, MIinsnumb, MNappamtV, MNapply_amt)
                        MNinstamt = MNapply_amt
                    Else
                        MIinsnumb = 0 'settlement
                        MNrebate = Val(GetDsValue(MRbtrnf, "rebate", ii))
                        MIrebate_mth = Val(GetDsValue(MRbtrnf, "rebate_mth", ii))
                        MNinstamt = Val(GetDsValue(MRbvehf, "loan")) + Val(GetDsValue(MRbvehf, "interest")) - (Val(GetDsValue(MRbvehf, "tot_flappd")) + Val(GetDsValue(MRbvehf, "tot_flaipd"))) - MNrebate
                    End If

                    MNlte_pd = Val(GetDsValue(MRbtrnf, "lte_pd", ii))
                    MNover_short = (Val(GetDsValue(MRbtrnf, "Cash_Pd", ii)) + Val(GetDsValue(MRbtrnf, "Chq_Pd", ii)) - Val(GetDsValue(MRbtrnf, "lte_pd", ii))) - MNinstamt
                    MNbal_hireBlok = Val(GetDsValue(MRblokf, "loan")) + Val(GetDsValue(MRblokf, "interest"))
                    MNbalance = MNbal_hireBlok - Val(GetDsValue(MRblokf, "tot_inspd")) - MNinstamt - MNrebate - MNRebateBlok

                    If GetDsValue(MRbtrnf, "pay_type", ii) = "I" Then
                        '**************
                        Dim vLDcompl_dt As Date
                        Dim MScloseAC As String
                        Dim LNover_Short As Decimal

                        If Math.Abs((MNinstamt + MNlte_pd + MNover_short) - (MNcash_Pd + MNChq_pd)) > 0.0000001 Then
                            If PROMPT = False Then MsgBox("Total payable is not equal to amount paid!", vbExclamation)
                            Exit Sub
                        End If
                        If MNcash_Pd = 0 And MNChq_pd = 0 Then
                            If PROMPT = False Then MsgBox("Amount paid is zero!", vbExclamation)
                            Exit Sub
                        End If

                        If MIno_inspd + MIinsnumb >= MIno_ins Or
                            MNtot_inspdBlok + MNinstamt >= MNbal_hireBlok - MNRebateBlok Then
                            MScloseAC = "Y"
                        Else
                            MScloseAC = "N"
                        End If

                        PCalPrinIntInstall(MRbvehf, MNfla_ppd, MNfla_ipd, MNr78_ppd, MNr78_ipd, MNappamtV, MIinsnumb)  ' update hpbveh01.ac_status,no_inspd,prin&int
                        MBflag = PUpdateRecordHPbtrn01(MNbalance, MNover_short, MNfla_ppd, MNfla_ipd, MNr78_ppd, MNr78_ipd, MSvoucher, MSvouExt)
                        Dim MIno_curVeh As Decimal, MNnxtIns_amt As Decimal
                        MIno_curVeh = 0 : MNnxtIns_amt = 0
                        If IsDate(GetDsValue(MRblokf, "compl_dt")) Then
                            vLDcompl_dt = CDate(GetDsValue(MRblokf, "compl_dt"))
                        End If

                        LNover_Short = 0
                        If MScloseAC = "Y" Then
                            vLDcompl_dt = MDpay_dt
                        Else
                            LNover_Short = MNover_short
                            ' need to adjust next instalment amount
                            ' need to calculate no_curveh
                            With MRbvehf
                                For x = 0 To RowCount(MRbvehf) - 1
                                    If (GetDsValue(MRbvehf, "ac_status", x) <> "C" And Val(GetDsValue(MRbvehf, "no_inspd", x)) < Val(GetDsValue(MRbvehf, "no_ins", x))) Then
                                        MIno_curVeh = MIno_curVeh + 1
                                        If Val(GetDsValue(MRbvehf, "no_inspd", x)) = 0 Then
                                            MNnxtIns_amt = MNnxtIns_amt + Val(GetDsValue(MRbvehf, "fst_ins", x))
                                        ElseIf Val(GetDsValue(MRbvehf, "no_inspd", x)) + 1 = Val(GetDsValue(MRbvehf, "no_ins", x)) Then
                                            MNnxtIns_amt = MNnxtIns_amt + Val(GetDsValue(MRbvehf, "lst_ins", x))
                                        Else
                                            MNnxtIns_amt = MNnxtIns_amt + Val(GetDsValue(MRbvehf, "ins_amt", x))
                                        End If
                                    End If
                                Next x
                            End With
                        End If

                        Dim compl_dt As String = " null "
                        If MScloseAC = "Y" Then
                            compl_dt = " convert(datetime,'" & MDpay_dt & "',103) "
                        End If
                        Dim nxt_insdt As String = " null "
                        If MScloseAC <> "Y" Then
                            If isLastInst AndAlso MIinsnumb = -1 Then
                                nxt_insdt = " convert(datetime,'" & cls05ZWheels.P0calday(MDnxt_insDt, 0, MIins_day) & "',103) "
                            Else
                                nxt_insdt = " convert(datetime,'" & cls05ZWheels.P0calday(MDnxt_insDt, MIinsnumb, MIins_day) & "',103) "
                            End If
                        End If

                        MSsql = "UPDATE hpblok01 SET lst_insdt=convert(datetime,'" & MDpay_dt & "',103),no_inspd=" & MIno_inspd + MIinsnumb _
                            & ",tot_inspd=tot_inspd+" & MNinstamt & ",tot_ltepd=tot_ltepd+" & MNlte_pd _
                            & ",tot_flappd=tot_flappd+" & MNfla_ppd & ",tot_flaipd=tot_flaipd+" & MNfla_ipd _
                            & ",tot_r78ppd=tot_r78ppd+" & MNr78_ppd & ",tot_r78ipd=tot_r78ipd+" & MNr78_ipd _
                            & ",ac_status='" & IIf(MScloseAC = "Y", "C", "O") & "',no_curveh=" & MIno_curVeh & ",nxt_insdt=" & nxt_insdt & "," _
                            & "nxtins_amt=" & MNnxtIns_amt & ",compl_dt=" & compl_dt & ",over_short=" & LNover_Short & " WHERE blockno='" & vblockno & "'"
                        cls00Connection.UpdateDataZW(MSsql)
                        '-----------

                        cls00Connection.UpdateDataZW("UPDATE HPBVEH01 SET Set_Dt = convert(datetime,'" & MDpay_dt & "',103) WHERE BLOCKNO = '" & cls00Regional.String_Filter(vblockno) & "' AND ISNULL(No_Ins,0)=ISNULL(No_InsPd,0) ")

                    Else
                        '******************
                        Dim MScloseAC As String
                        If Math.Abs((MNinstamt + MNlte_pd + MNover_short) - (MNcash_Pd + MNChq_pd)) > 0.0000001 Then
                            If PROMPT = False Then MsgBox("Total payable is not equal to amount paid!", vbExclamation)
                            'PSettlement = False
                            GoTo Outer
                        End If
                        If MNcash_Pd = 0 And MNChq_pd = 0 Then
                            If PROMPT = False Then MsgBox("Amount paid is zero!", vbExclamation)
                            'PSettlement = False
                            GoTo Outer
                        End If

                        'PshowBar("Saving in process...")
                        With MRbvehf
                            MNfla_ppd = Val(GetDsValue(MRbvehf, "loan")) - Val(GetDsValue(MRbvehf, "tot_flappd"))
                            MNfla_ipd = Val(GetDsValue(MRbvehf, "interest")) - Val(GetDsValue(MRbvehf, "tot_flaipd")) - MNrebate
                            MNr78_ppd = Val(GetDsValue(MRbvehf, "loan")) - Val(GetDsValue(MRbvehf, "tot_r78ppd"))
                            MNr78_ipd = Val(GetDsValue(MRbvehf, "interest")) - Val(GetDsValue(MRbvehf, "tot_r78ipd")) - MNrebate
                        End With
                        MSsql = "UPDATE hpbveh01 SET ac_status='C',no_inspd=" & MIno_insVeh _
                                    & ",set_dt=convert(datetime,'" & MDpay_dt & "',103),set_amt=" & Val(MNapply_amt) _
                                    & ",rebate=" & MNrebate & ",tot_flappd=tot_flappd+" & MNfla_ppd _
                                    & ",tot_flaipd=tot_flaipd+" & MNfla_ipd _
                                    & ",tot_r78ppd=tot_r78ppd+" & MNr78_ppd _
                                    & ",tot_r78ipd=tot_r78ipd+" & MNr78_ipd _
                                    & ",rebate_mth= " & MIrebate_mth _
                                    & " WHERE hp_ac='" & MShp_ac & "' and BlockNo='" & vblockno & "'"
                        cls00Connection.UpdateDataZW(MSsql)

                        MSsql = "UPDATE hpbtrn01 SET instamt=" & MNinstamt + MNover_short & ",lte_pd=" & MNlte_pd & ",balance=" & MNbalance & "," _
                                    & "over_short=" & MNover_short & ",fla_ppd=" & MNfla_ppd & ",fla_ipd=" & MNfla_ipd & ",r78_ppd=" & MNr78_ppd & ",r78_ipd=" & MNr78_ipd & ",rebate=" & MNrebate & " WHERE voucher='" & Strings.Left(cls00Regional.String_Filter(MSvoucher), 11) & "' AND vouext='" & Strings.Left(cls00Regional.String_Filter(MSvouExt), 3) & "' "  ' 11 fields
                        cls00Connection.UpdateDataZW(MSsql)

                        MScloseAC = IIf(Val(GetDsValue(MRblokf, "no_curveh")) - 1 = 0, "Y", "N")
                        MSsql = "UPDATE hpblok01 SET over_short=over_short+" & MNover_short _
                                    & ",tot_inspd=tot_inspd+" & MNover_short + MNinstamt & ",tot_ltepd=tot_ltepd+" & MNlte_pd _
                                    & ",tot_flappd=tot_flappd+" & MNfla_ppd & ",tot_flaipd=tot_flaipd+" & MNfla_ipd _
                                    & ",tot_r78ppd=tot_r78ppd+" & MNr78_ppd & ",tot_r78ipd=tot_r78ipd+" & MNr78_ipd _
                                    & ",rebate=rebate+" & MNrebate & ",no_curveh=no_curveh-1," _
                                    & "nxtins_amt=nxtins_amt-" & MNnxtIns_amtVeh _
                                    & " WHERE blockno='" & vblockno & "'"
                        cls00Connection.UpdateDataZW(MSsql)

                        If MScloseAC = "Y" Then
                            MSsql = "UPDATE hpblok01 SET ac_status='C',nxtins_amt=0,over_short=0," _
                                & "no_inspd=no_ins,nxt_insdt=Null,lst_insdt=convert(datetime,'" & MDpay_dt & "',103),compl_dt=convert(datetime,'" & MDpay_dt & "',103) " _
                                & "WHERE blockno='" & vblockno & "'"
                            cls00Connection.UpdateDataZW(MSsql)
                            ' replace lst_insdt with mdpay_dt
                            ' is important, it is treated as set_dt in report
                        End If
Outer:
                    End If
                Next ii
            Else
                If PROMPT = False Then MsgBox("No detail/transaction to recalculate!", vbInformation)
            End If
        End If

        'Dim LSadv_pmt As String
        Dim LDagmt_dt As Date, LDcompl_dt As Date, LDdue_1st As Date
        Dim LIno_ins As Integer, LIins_day As Integer
        Dim LRtempf As New DataSet

        MSsql = "SELECT agmt_dt,adv_pmt,no_ins from hpblok01 WHERE blockno='" & vblockno & "'"
        LRtempf = cls00Connection.getDataSetZW(MSsql)

        With LRtempf
            If RowCount(LRtempf) > 0 Then
                LDagmt_dt = CDate(GetDsValue(LRtempf, "agmt_dt"))
                LIins_day = DateAndTime.Day(LDagmt_dt)

                If GetDsValue(LRtempf, "adv_pmt") = "Y" Then
                    LDdue_1st = LDagmt_dt
                Else
                    LDdue_1st = DateAdd(DateInterval.Month, 1, LDagmt_dt)
                End If

                LIno_ins = GetDsValue(LRtempf, "no_ins")

                If LIno_ins > 0 Then
                    LDcompl_dt = DateAdd(DateInterval.Month, MIno_ins - 1, LDdue_1st)
                Else
                    LDcompl_dt = LDdue_1st
                End If
            End If
        End With

        MSsql = "UPDATE hpblok01 SET compl_dt=convert(datetime,'" & LDcompl_dt & "',103) WHERE blockno='" & vblockno & "'"
        cls00Connection.UpdateDataZW(MSsql)
        LRtempf.Clear() : LRtempf.Dispose()
        Call pcom_block_recalculate(vblockno, MNbal_hireBlok)
    End Sub

    Private Sub pRecalculateBLOKInfo(ByVal pBlockNo As String)

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_inspd = (SELECT SUM(instamt) FROM HPBTRN01 WHERE BLOCKNO = HPBLOK01.BLOCKNO) WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_inspd = 0 WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND tot_inspd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET rebate = (SELECT SUM(rebate) FROM HPBTRN01 WHERE BLOCKNO = HPBLOK01.BLOCKNO) WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_inspd = 0 WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND rebate IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_ltepd = (SELECT SUM(lte_pd) FROM HPBTRN01 WHERE BLOCKNO = HPBLOK01.BLOCKNO) WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_ltepd = 0 WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND tot_ltepd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_flappd = (SELECT SUM(fla_ppd) FROM HPBTRN01 WHERE BLOCKNO = HPBLOK01.BLOCKNO) WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_flappd = 0 WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND tot_flappd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_flaipd = (SELECT SUM(fla_ipd) FROM HPBTRN01 WHERE BLOCKNO = HPBLOK01.BLOCKNO) WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_flaipd = 0 WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND tot_flaipd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_r78ppd = (SELECT SUM(r78_ppd) FROM HPBTRN01 WHERE BLOCKNO = HPBLOK01.BLOCKNO) WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_r78ppd = 0 WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND tot_r78ppd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_r78ipd = (SELECT SUM(r78_ipd) FROM HPBTRN01 WHERE BLOCKNO = HPBLOK01.BLOCKNO) WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET tot_r78ipd = 0 WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND tot_r78ipd IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET nxtins_amt = fst_ins WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND no_inspd=0 OR no_inspd IS NULL ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET nxtins_amt = lst_ins WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND no_inspd+1=no_ins ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET nxtins_amt = ins_amt WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND no_inspd>0 AND no_inspd+1<no_ins ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET nxtins_amt = 0 WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND nxtins_amt IS NULL ")

        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET over_short = (SELECT SUM(over_short) FROM HPBTRN01 WHERE BLOCKNO = HPBLOK01.BLOCKNO) WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' ")
        cls00Connection.UpdateDataZW("UPDATE HPBLOK01 SET over_short = 0 WHERE BLOCKNO = '" & cls00Regional.String_Filter(pBlockNo) & "' AND over_short IS NULL ")

    End Sub

    Public Sub pcom_block_recalculate(ByRef MSblockno As String, ByRef MNbal_hireBlok As Double)
        Dim lRsHPBTRN01 As New DataSet, LNtotInsPd As Double, LNrebate As Double, MSsql As String

        Call pRecalculateBLOKInfo(MSblockno)

        MSsql = "SELECT Cash_Pd,Chq_Pd,lte_pd,rebate,code FROM HPBTRN01 WHERE BlockNo = '" & cls00Regional.String_Filter(MSblockno) & "' " _
              & "ORDER BY Pay_Dt,Voucher "
        With lRsHPBTRN01
            lRsHPBTRN01 = cls00Connection.getDataSetZW(MSsql)
            LNtotInsPd = 0
            If RowCount(lRsHPBTRN01) > 0 Then
                For a = 0 To RowCount(lRsHPBTRN01) - 1
                    LNtotInsPd = LNtotInsPd + Val(GetDsValue(lRsHPBTRN01, "Cash_Pd", a)) + Val(GetDsValue(lRsHPBTRN01, "Chq_Pd", a)) - Val(GetDsValue(lRsHPBTRN01, "lte_pd", a))
                    LNrebate = LNrebate + Val(GetDsValue(lRsHPBTRN01, "rebate", a))
                    cls00Connection.UpdateDataZW("update HPBTRN01 set Balance=" & MNbal_hireBlok - LNtotInsPd - LNrebate & " where code=" & GetDsValue(lRsHPBTRN01, "code", a))
                Next a
            End If
        End With
    End Sub
    'finish
    Private Function PUpdateRecordHPblok01(ByVal vblockno As String) As Boolean
        PUpdateRecordHPblok01 = False
        Dim MSsql As String = "UPDATE hpblok01 SET ac_status=' '," _
                & "no_curveh=no_orgveh,no_inspd=0,nxt_insdt=due_1st,lst_insdt=null ,nxtins_amt=(SELECT SUM(isnull(fst_ins,0)) AS MNInstamt from hpbveh01 WHERE blockno='" & vblockno & "')," _
                & "over_short=0,tot_inspd=0,tot_ltepd=0,tot_flappd=0,tot_flaipd=0," _
                & "tot_r78ppd=0,tot_r78ipd=0,rebate=0,compl_dt=null WHERE blockno='" & cls00Regional.String_Filter(vblockno) & "'"
        If cls00Connection.UpdateDataZW(MSsql) = False Then Exit Function
        PUpdateRecordHPblok01 = True
    End Function
    'finish
    Private Function PUpdateRecordHPbveh01(ByVal vblockno As String) As Boolean
        PUpdateRecordHPbveh01 = False
        Dim MSsql As String
        MSsql = "UPDATE hpbveh01 SET ac_status=' ',no_inspd=0,set_dt=null ,set_amt=0,rebate=0," _
            & "tot_flappd=0,tot_flaipd=0,tot_r78ppd=0,tot_r78ipd=0,rebate_mth=0 WHERE blockno='" & cls00Regional.String_Filter(vblockno) & "'"
        cls00Connection.UpdateDataZW(MSsql)
        PUpdateRecordHPbveh01 = True
    End Function
    'finish
    Private Sub PCalPrinIntInstall(ByRef MRbvehf As DataSet, ByRef MNfla_ppd As Decimal, ByRef MNfla_ipd As Decimal, ByRef MNr78_ppd As Decimal, ByRef MNr78_ipd As Decimal, ByRef MNappamtV() As Decimal, ByRef MIinsnumb As Decimal)
        ' use mnapply_amt instead of mninstamt
        ' break mnapply_amt into every vehicle
        'PshowBar("Calculating principle and interest...")
        Dim LNfla_ppd, LNfla_ipd As Decimal
        Dim LNr78_ppd, LNr78_ipd As Decimal
        'Dim LNfst_ins, LNins_amt, LNlst_ins As Decimal

        Dim LIstart, LIend As Integer
        Dim LNbase, LNweight As Single
        Dim LNtemp As Decimal

        Dim Lsac_status, LShp_ac As String
        Dim LIno_inspd As Integer

        With MRbvehf
            MNfla_ppd = 0 : MNfla_ipd = 0
            MNr78_ppd = 0 : MNr78_ipd = 0
            Dim ii As Integer = 0
            For a = 0 To RowCount(MRbvehf) - 1
                'Reset value to 0 to avoid miscalculation when No_InsPd > 1
                LNr78_ppd = 0   ' --/
                If ((GetDsValue(MRbvehf, "ac_status", a) <> "C" And Val(GetDsValue(MRbvehf, "no_inspd", a)) < Val(GetDsValue(MRbvehf, "no_ins", a)))) OrElse MIinsnumb = -1 Then
                    ' ***********************************************
                    ' flat rate
                    LShp_ac = GetDsValue(MRbvehf, "hp_ac", a)
                    LNfla_ppd = MNappamtV(ii) / (Val(GetDsValue(MRbvehf, "loan", a)) + Val(GetDsValue(MRbvehf, "interest", a))) * Val(GetDsValue(MRbvehf, "loan", a))

                    If GNrndPnt = 0.5 Then
                        LNfla_ppd = cls05ZWheels.Roud(LNfla_ppd, GIdecPrin)
                    Else
                        ' decimal be 0
                        If Int(LNfla_ppd * 100) / 100 - Int(LNfla_ppd) >= GNrndPnt Then
                            LNfla_ppd = Int(LNfla_ppd) + 1
                        Else
                            LNfla_ppd = Int(LNfla_ppd)
                        End If
                    End If
                    LNfla_ipd = MNappamtV(ii) - LNfla_ppd


                    MNfla_ppd = MNfla_ppd + LNfla_ppd
                    MNfla_ipd = MNfla_ipd + LNfla_ipd

                    ' *****************************************
                    ' Rule 78
                    LNbase = Val(GetDsValue(MRbvehf, "no_ins", a)) * (Val(GetDsValue(MRbvehf, "no_ins", a)) + 1)
                    ' if miinsnums = 0 then prin & int=0
                    ' actual it is not accurate
                    Select Case MIinsnumb
                        Case -1
                            LNweight = Val(GetDsValue(MRbvehf, "no_ins", a)) - Val(GetDsValue(MRbvehf, "no_inspd", a)) + 1
                            LNr78_ipd = 2 * LNweight / LNbase * Val(GetDsValue(MRbvehf, "interest", a))
                            If GNrndPnt = 0.5 Then
                                LNr78_ipd = cls05ZWheels.Roud(LNr78_ipd, GIdecInt)
                            Else
                                If Int(LNr78_ipd * 100) / 100 - Int(LNr78_ipd) >= GNrndPnt Then
                                    LNr78_ipd = Int(LNr78_ipd) + 1
                                Else
                                    LNr78_ipd = Int(LNr78_ipd)
                                End If
                            End If
                            LNr78_ipd = LNr78_ipd * -1
                        Case 1
                            LNweight = Val(GetDsValue(MRbvehf, "no_ins", a)) - Val(GetDsValue(MRbvehf, "no_inspd", a))
                            LNr78_ipd = 2 * LNweight / LNbase * Val(GetDsValue(MRbvehf, "interest", a))
                            If GNrndPnt = 0.5 Then
                                LNr78_ipd = cls05ZWheels.Roud(LNr78_ipd, GIdecInt)
                            Else
                                If Int(LNr78_ipd * 100) / 100 - Int(LNr78_ipd) >= GNrndPnt Then
                                    LNr78_ipd = Int(LNr78_ipd) + 1
                                Else
                                    LNr78_ipd = Int(LNr78_ipd)
                                End If
                            End If
                        'Case -1 '[CHENGWENKAI]ST201301-165 1640 29012013
                        '    LNweight = Val(GetDsValue(MRbvehf, "no_ins", a)) - Val(GetDsValue(MRbvehf, "no_inspd", a))
                        '    LNr78_ipd = 2 * LNweight / LNbase * Val(GetDsValue(MRbvehf, "interest", a))
                        '    If GNrndPnt = 0.5 Then
                        '        LNr78_ipd = cls05ZWheels.Roud(LNr78_ipd, GIdecInt)
                        '    Else
                        '        If Int(LNr78_ipd * 100) / 100 - Int(LNr78_ipd) >= GNrndPnt Then
                        '            LNr78_ipd = Int(LNr78_ipd) + 1
                        '        Else
                        '            LNr78_ipd = Int(LNr78_ipd)
                        '        End If
                        '    End If
                        Case Is > 1
                            LNr78_ipd = 0   ' --/
                            LIstart = Val(GetDsValue(MRbvehf, "no_inspd", a)) + 1
                            LIend = Val(GetDsValue(MRbvehf, "no_inspd", a)) + MIinsnumb
                            Do While LIstart <= LIend
                                LNweight = Val(GetDsValue(MRbvehf, "no_ins", a)) - LIstart + 1
                                LNtemp = 2 * LNweight / LNbase * Val(GetDsValue(MRbvehf, "interest", a))
                                If GNrndPnt = 0.5 Then
                                    LNtemp = cls05ZWheels.Roud(LNtemp, GIdecInt)
                                Else
                                    If Int(LNtemp * 100) / 100 - Int(LNtemp) >= GNrndPnt Then
                                        LNtemp = Int(LNtemp) + 1
                                    Else
                                        LNtemp = Int(LNtemp)
                                    End If
                                End If
                                ' roundup point, normaly is 2 and 0.50
                                LNr78_ipd = LNr78_ipd + LNtemp
                                LIstart = LIstart + 1
                            Loop
                        Case Else  ' 0 or others
                            LNr78_ipd = 0
                    End Select
                    'If MIinsnumb < 0 Then '[CHENGWENKAI]ST201301-165 1640 29012013
                    '    LNr78_ipd = (-1) * LNr78_ipd
                    'End If
                    LNr78_ppd = MNappamtV(ii) - LNr78_ipd
                    'If MIinsnumb < 0 Then '[CHENGWENKAI]ST201301-165 1640 29012013
                    '    LNr78_ppd = (-1) * LNr78_ppd
                    'End If
                    MNr78_ppd = MNr78_ppd + LNr78_ppd
                    MNr78_ipd = MNr78_ipd + LNr78_ipd

                    If Val(GetDsValue(MRbvehf, "no_inspd", a)) + MIinsnumb >= Val(GetDsValue(MRbvehf, "no_ins", a)) Then
                        Lsac_status = "C"
                        LIno_inspd = Val(GetDsValue(MRbvehf, "no_ins", a))
                    Else
                        Lsac_status = " "
                        LIno_inspd = Val(GetDsValue(MRbvehf, "no_inspd", a)) + MIinsnumb
                    End If

                    'Should not calculate Prin & Int when Inst No Pd is 0. Ref MEMO in S/T
                    If MIinsnumb = 0 Then
                        'Public variable to store Prin & Int for Block Disc Header and Transactions.
                        MNfla_ppd = 0
                        MNfla_ipd = 0
                        MNr78_ppd = 0
                        MNr78_ipd = 0
                        'Local variable to store Prin & Int for Vehicles
                        LNfla_ppd = 0
                        LNfla_ipd = 0
                        LNr78_ppd = 0
                        LNr78_ipd = 0
                    End If '[ANDREW/] ST0903-36

                    cls00Connection.UpdateDataZW("UPDATE hpbveh01 SET tot_flappd=tot_flappd+" & LNfla_ppd & ",tot_flaipd=tot_flaipd+" & LNfla_ipd & ",tot_r78ppd=tot_r78ppd+" & LNr78_ppd & ",tot_r78ipd=tot_r78ipd+" & LNr78_ipd _
                        & ",ac_status='" & Lsac_status & "',no_inspd=" & LIno_inspd & " WHERE BlockNo='" & GetDsValue(MRbvehf, "BlockNo", a) & "' And hp_ac='" & LShp_ac & "' ")
                    MRbvehf.Tables(0).Rows(a)!no_inspd = LIno_inspd
                    MRbvehf.Tables(0).Rows(a)!tot_flappd = MRbvehf.Tables(0).Rows(a)!tot_flappd + LNfla_ppd
                    MRbvehf.Tables(0).Rows(a)!tot_flaipd = MRbvehf.Tables(0).Rows(a)!tot_flaipd + LNfla_ipd
                    MRbvehf.Tables(0).Rows(a)!tot_r78ppd = MRbvehf.Tables(0).Rows(a)!tot_r78ppd + LNr78_ppd
                    MRbvehf.Tables(0).Rows(a)!tot_r78ipd = MRbvehf.Tables(0).Rows(a)!tot_r78ipd + LNr78_ipd
                    MRbvehf.Tables(0).Rows(a)!ac_status = Lsac_status
                End If
                ii = ii + 1
            Next a
        End With
        'MRbvehf.Requery()   'This line is import for later update blok
        'PshowBar("Principal and interest are calculated.")
    End Sub
    'finish
    Private Function PUpdateRecordHPbtrn01(ByVal MNbalance As Double, ByVal MNover_short As Double, ByVal MNfla_ppd As Double, ByVal MNfla_ipd As Double, ByVal MNr78_ppd As Double, ByVal MNr78_ipd As Double, ByVal MSvoucher As String, ByVal MSvouExt As String) As Boolean
        PUpdateRecordHPbtrn01 = False
        Dim MSsql As String
        MSsql = "UPDATE hpbtrn01 SET balance=" & MNbalance & ",over_short=" & MNover_short & "," _
                & "fla_ppd=" & MNfla_ppd & ",fla_ipd=" & MNfla_ipd & ",r78_ppd=" & MNr78_ppd & ",r78_ipd=" & MNr78_ipd & " WHERE voucher='" & Strings.Left(cls00Regional.String_Filter(MSvoucher), 11) & "' AND vouext='" & Strings.Left(cls00Regional.String_Filter(MSvouExt), 3) & "'"
        If cls00Connection.UpdateDataZW(MSsql) = False Then Exit Function
        PUpdateRecordHPbtrn01 = True
    End Function
    'finish
    Private Sub PGetNextInstalment(ByRef MRbvehf As DataSet, ByRef MIinsnumb As Decimal, ByRef MNappamtV() As Decimal, ByRef MNapply_amt As Decimal)
        Dim LIno_inspd As Integer
        MNapply_amt = 0
        Select Case MIinsnumb
            Case -1
                With MRbvehf
                    Dim ii As Integer = 0
                    For a = 0 To RowCount(MRbvehf) - 1
                        If Val(GetDsValue(MRbvehf, "no_inspd", a)) = 0 Then
                            MNappamtV(ii) = Val(GetDsValue(MRbvehf, "fst_ins", a)) * -1
                        ElseIf Val(GetDsValue(MRbvehf, "no_inspd", a)) = Val(GetDsValue(MRbvehf, "no_ins", a)) Then
                            MNappamtV(ii) = Val(GetDsValue(MRbvehf, "lst_ins", a)) * -1
                        Else
                            MNappamtV(ii) = Val(GetDsValue(MRbvehf, "ins_amt", a)) * -1
                        End If
                        MNapply_amt = MNapply_amt + MNappamtV(ii)
                        ii = ii + 1
                    Next a
                End With
            Case 0
            Case 1
                ' generate the appamtv(i) for the procedure
                ' to break vehicle prin & int
                With MRbvehf
                    Dim ii As Integer = 0
                    For a = 0 To RowCount(MRbvehf) - 1
                        If (GetDsValue(MRbvehf, "ac_status", a) <> "C" And Val(GetDsValue(MRbvehf, "no_inspd", a)) < Val(GetDsValue(MRbvehf, "no_ins", a))) Then
                            If Val(GetDsValue(MRbvehf, "no_inspd", a)) = 0 Then
                                MNappamtV(ii) = Val(GetDsValue(MRbvehf, "fst_ins", a))
                            ElseIf Val(GetDsValue(MRbvehf, "no_inspd", a)) = Val(GetDsValue(MRbvehf, "no_ins", a)) - 1 Then
                                MNappamtV(ii) = Val(GetDsValue(MRbvehf, "lst_ins", a))
                            Else
                                MNappamtV(ii) = Val(GetDsValue(MRbvehf, "ins_amt", a))
                            End If
                        End If
                        MNapply_amt = MNapply_amt + MNappamtV(ii)
                        ii = ii + 1
                    Next a
                End With

            Case Is > 1
                With MRbvehf
                    Dim ii As Integer = 0, jj As Integer = 0

                    For a = 0 To RowCount(MRbvehf) - 1
                        'Reset the applied amount when No. of Installment is Greater than ZERO
                        MNappamtV(ii) = 0   ' --/
                        If (GetDsValue(MRbvehf, "ac_status", a) <> "C" And Val(GetDsValue(MRbvehf, "no_inspd", a)) + ii + 1 < Val(GetDsValue(MRbvehf, "no_ins", a))) Then
                            jj = Val(GetDsValue(MRbvehf, "no_ins", a)) - Val(GetDsValue(MRbvehf, "no_inspd", a)) ' no of left
                            jj = IIf(MIinsnumb <= jj, MIinsnumb, jj) ' the less one
                            LIno_inspd = Val(GetDsValue(MRbvehf, "no_inspd", a))
                            Do While jj > 0
                                If LIno_inspd = 0 Then
                                    MNappamtV(ii) = MNappamtV(ii) + Val(GetDsValue(MRbvehf, "fst_ins", a))
                                ElseIf LIno_inspd = Val(GetDsValue(MRbvehf, "no_ins", a)) - 1 Then
                                    MNappamtV(ii) = MNappamtV(ii) + Val(GetDsValue(MRbvehf, "lst_ins", a))
                                Else
                                    MNappamtV(ii) = MNappamtV(ii) + Val(GetDsValue(MRbvehf, "ins_amt", a))
                                End If
                                jj = jj - 1
                                LIno_inspd = LIno_inspd + 1
                            Loop
                        End If
                        MNapply_amt = MNapply_amt + MNappamtV(ii)
                        ii = ii + 1
                    Next a
                End With
        End Select
    End Sub

    Public Sub M02PAYV_pCheckBDTrans(ByVal pVoucherNumber As String)
        Call M02PAYV_pCheckBDTrans(pVoucherNumber, "")
    End Sub

    Public Sub M02PAYV_pCheckBDTrans(ByVal pVoucherNumber As String, ByVal pBlockNo As String)
        Try
            Dim strSql As String = "select A.*, B.PaymentDate from m02PayvDet A, m02Payv B where A.VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' And A.VoucherNumber=B.VoucherNumber And (B.PostStatus='O' Or B.PostStatus='V') And A.SubCode in ('HPFI','HPFS') "
            If pBlockNo <> "" Then
                strSql = strSql & " And A.RefType='" & cls00Regional.String_Filter(pBlockNo) & "'"
            End If
            Dim dsPayvDet As DataSet = cls00Connection.getDataSet(strSql)
            If cls02Payv.pHPFIHPFS_CheckTrans(pVoucherNumber) <> "" Then Exit Sub
            For i = 0 To RowCount(dsPayvDet) - 1
                strSql = "UPDATE HPBVEH01 SET Rebate = Rebate - " & _
                         "(SELECT Rebate FROM HPBTRN01 WHERE BlockNo = HPBVEH01.BlockNo " & _
                         "AND Hp_Ac = '" & cls00Regional.String_Filter(GetDsValue(dsPayvDet, "CostCode", i)) & "' " & _
                         "AND Journal_No = '" & cls00Regional.String_Filter(GetDsValue(dsPayvDet, "Code", i)) & "') " & _
                         "WHERE BlockNo = '" & cls00Regional.String_Filter(GetDsValue(dsPayvDet, "RefType", i)) & "' " & _
                         "AND Hp_Ac = '" & cls00Regional.String_Filter(GetDsValue(dsPayvDet, "CostCode", i)) & "' "
                cls00Connection.UpdateDataZW(strSql)
                cls00Connection.UpdateDataZW("Delete from HPBTRN01 where Voucher = '" & cls00Regional.String_Filter(GetDsValue(dsPayvDet, "Code", i)) & "'")

                Call VHP01_HPBLOK01_Update(GetDsValue(dsPayvDet, "RefType", i), GetDsValue(dsPayvDet, "subcode", i), "R")
                Call cls05BD.vhp01_HPBLOK01_Close(GetDsValue(dsPayvDet, "subcode", i), GetDsValue(dsPayvDet, "RefType", i), "C", _
                    GetDsValue(dsPayvDet, "PaymentDate", i), Val(GetDsValue(dsPayvDet, "InstAmt", i)), 0, _
                    "R", GetDsValue(dsPayvDet, "VoucherNumber", i), "", GetDsValue(dsPayvDet, "PaymentDate", i))
                If vppSysEventLog = "Y" Then
                    Call cls07Maintain.EventLog_Insert(vpStaffId, "BDTRANS", GetDsValue(dsPayvDet, "RefType", i), "AUTO-DEL", Now, 0, 0, 0, "", cls00Regional.String_Filter(pVoucherNumber) & " - TRANSACTION VOID!", "")
                End If
            Next
        Catch ex As Exception
            MsgBox("<z05BD.M02PAYV_pCheckBDTrans> " & ex.Message)
            cls07Maintain.ErrorLog_Insert("BD", 0, ex.Message, "M02PAYV_pCheckBDTrans", pVoucherNumber)
        End Try
    End Sub

    Public Sub M02PAYV_pCheckBDTransByBlockNo(ByVal pBlockNo As String)
        Try
            Dim dsPayvDet As DataSet = cls00Connection.getDataSet("select Distinct A.VoucherNumber from m02PayvDet A, m02Payv B where A.RefType='" & cls00Regional.String_Filter(pBlockNo) & "' And A.VoucherNumber=B.VoucherNumber And (B.PostStatus='O' Or B.PostStatus='V') And A.SubCode in ('HPFI','HPFS')")
            For i = 0 To RowCount(dsPayvDet) - 1
                M02PAYV_pCheckBDTrans(GetDsValue(dsPayvDet, "VoucherNumber", i), pBlockNo)
            Next
        Catch ex As Exception
            MsgBox("<z05BD.M02PAYV_pCheckBDTrans> " & ex.Message)
            cls07Maintain.ErrorLog_Insert("BD", 0, ex.Message, "M02PAYV_pCheckBDTransByBlockNo", pBlockNo)
        End Try
    End Sub

    Public Sub m05BD_UpdateBlockVehicleNo(ByVal blockNo As String)
        Dim strSql As String =
            "WITH VehicleNo AS (
                SELECT BLOCKNO, CASE WHEN A.SourceFrom like 'HP%' then B.REG_NO WHEN A.SourceFrom LIKE 'HIRE%' THEN C.ItemSNo END AS REG_NO 
                FROM hpbveh01 A LEFT JOIN hpmast01 B ON A.hp_ac=B.hp_ac 
                Left Join [" & vpSqlDatabase & "].dbo.m21RentalItems C ON A.RentalItemID=C.RentItemID
            )
            UPDATE X SET X.VEHICLE_NO=(
            SELECT 
	            LEFT(ISNULL(STUFF(
	            (
		            SELECT ':'+REG_NO FROM VehicleNo A WHERE A.BLOCKNO=X.BLOCKNO FOR XML PATH('')
	            ), 1, 1, ''), ''), 100)
            )
            FROM HPBLOK01 X WHERE 1=1"

        If Not blockNo.Equals(String.Empty) Then
            strSql = strSql & " AND X.BlockNo='" & cls00Regional.String_Filter(blockNo) & "'"
        End If

        cls00Connection.UpdateDataZW(strSql)

    End Sub

#End Region
End Class
