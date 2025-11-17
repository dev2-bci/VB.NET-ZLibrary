Imports System.Data.SqlClient
Public Class z05LU

#Region "CASH BASED"

    Public Sub pRecalculate_LUMS_OLD(ByVal vLU_AC As String) ' this is old 
        If vLU_AC = "" Then Exit Sub
        Dim StrCondition As String = "   LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' "

        Dim dsHPLUMC01 As New DataSet
        dsHPLUMC01 = cls00Connection.getDataSetZW("select sum(isnull(LU_ADDCOST,0)) As AddCost from HPLUMC01 where Action='A' AND LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "'")
        Dim A As Double = Val(GetDsValue(dsHPLUMC01, "AddCost"))
        dsHPLUMC01.Clear()
        dsHPLUMC01 = cls00Connection.getDataSetZW("select sum(isnull(LU_ADDCOST,0)) As AddCost from HPLUMC01 where Action='S' AND LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "'")
        Dim B As Double = Val(GetDsValue(dsHPLUMC01, "AddCost"))
        Dim C As Double = A - B
        cls00Connection.UpdateDataZW("update HPLUMS01 set TOTALADDCOST='" & C & "' where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' ")

        If cls00Connection.UpdateDataZW("update HPLUMS01 set HP_BAL_HIRE=isnull(HP_LOANAMT,0)+isnull(HP_TERMSCHARGES,0)-isnull(HP_INST_PAID,0)  where " & StrCondition) = False Then
            MsgBox("Recalculate Error !")
        End If
        If cls00Connection.UpdateDataZW("update HPLUMS01 set TOTALSHORT= isnull(HP_BAL_HIRE,0) +isnull(TOTALADDCOST,0)  where " & StrCondition) = False Then
            MsgBox("Recalculate Error !")
        End If
        If cls00Connection.UpdateDataZW("update HPLUMS01 set LU_SUM=isnull(TOTALSHORT,0)  where " & StrCondition) = False Then
            MsgBox("Recalculate Error !")
        End If

        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("select * from HPLUMS01 where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' ")
        If GetDsValue(DsTemp, "status") = "V" Then Exit Sub

        'UPDATE 2 FILELDS TO 0 FOR ALL TRANS
        If cls00Connection.UpdateDataZW("update HPLUTR01 set LUSUM_BAL=0,LUADDSUM_BAL=0 where " & StrCondition) = False Then
            MsgBox("Recalculate Error !")
        End If

        'DELETE OPENING
        Dim DsTrans As New DataSet
        DsTrans = cls00Connection.getDataSetZW("select CODE from HPLUTR01 where " & StrCondition & " and COSTTYPE='LU-OPENING' ")
        If RowCount(DsTrans) > 0 Then
            If cls00Connection.UpdateDataZW("DELETE FROM  HPLUTR01 where " & StrCondition & " and COSTTYPE='LU-OPENING' ") = False Then
                MsgBox("Recalculate Error !")
            End If
        End If
        DsTrans.Clear() : DsTrans.Dispose()

        'INSERT OPENING
        If cls00Connection.UpdateDataZW("INSERT INTO HPLUTR01(LU_AC,TRDATE,DUEDATE,COSTTYPE,SUBCLASS,TRREF,DESCRIPTION,DEBITBASE,CREDITBASE,BALANCE,LUSUM_BAL,LUADDSUM_BAL,ENTRYSTAFF,ENTRYDATE,LASTADDEDITSTAFF,LASTADDEDITDATE) VALUES (" &
                                       "'" & vLU_AC & "',CONVERT(DATETIME,'" & CDate(GetDsValue(DsTemp, "LUDATE")) & "',103),CONVERT(DATETIME,'" & CDate(GetDsValue(DsTemp, "LUDATE")) & "',103),'LU-OPENING','LU-PRINCIPAL', '" & GetDsValue(DsTemp, "HP_AC") & "','OPENING FOR HP A/C : " & GetDsValue(DsTemp, "HP_AC") & " VEHICLE : " & GetDsValue(DsTemp, "REG_NO") & " " & GetDsValue(DsTemp, "REV") & " LU SUM : " & Val(GetDsValue(DsTemp, "LU_SUM")) & "'," & Val(GetDsValue(DsTemp, "LU_SUM")) & ",0," & Val(GetDsValue(DsTemp, "LU_SUM")) & "," & Val(GetDsValue(DsTemp, "LU_SUM")) & ",0,'SYSTEM-GEN',CONVERT(DATETIME,'" & Now & "',103),'SYSTEM-GEN',CONVERT(DATETIME,'" & Now & "',103) )") = False Then
            MsgBox("Recalculate Error !")
        End If


        'LOOP TRANS RECALCULATE
        Dim mLUBalance As Double = Val(GetDsValue(DsTemp, "LU_SUM"))
        Dim mLUSumBal As Double = Val(GetDsValue(DsTemp, "LU_SUM"))
        Dim mLUAddCostBal As Double = 0

        Dim mLUSumPd As Double = 0
        Dim mLUAddCostPd As Double = 0
        Dim mLUAddCost As Double = 0
        Dim mOffSetBal As Double = 0
        DsTrans = New DataSet
        DsTrans = cls00Connection.getDataSetZW("SELECT * FROM HPLUTR01 where " & StrCondition & " order by trdate ,code ")

        mLUSumPd = 0
        mLUAddCostPd = 0
        mLUAddCost = 0
        mOffSetBal = 0

        Dim LUPrincipal As Double = 0, LUInterest As Double = 0 '[CHENGWENKAI]ST201212-168 1731 06122012
        Dim TTL_LUInterest As Double = 0 '[CHENGWENKAI]ST201212-168 1731 06122012
        For A = 0 To RowCount(DsTrans) - 1
            Select Case True
                Case UCase(GetDsValue(DsTrans, "COSTTYPE", A)) = "LU-OPENING"
                    Continue For
                Case UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-PRINCIPAL"
                    mLUBalance = mLUBalance + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))

                    mLUSumBal = mLUSumBal + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))
                    mLUAddCostBal = mLUAddCostBal

                    LUPrincipal = Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))  '[CHENGWENKAI]ST201212-168 1731 06122012
                    LUInterest = 0  '[CHENGWENKAI]ST201212-168 1731 06122012
                Case (UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-ADDSUM" Or UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-ADDINT") And Val(GetDsValue(DsTrans, "DEBITBASE", A)) <> 0
                    mLUBalance = mLUBalance + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))

                    mLUSumBal = mLUSumBal
                    mLUAddCost = mLUAddCost + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))
                    mLUAddCostBal = mLUAddCostBal + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))

                    LUPrincipal = 0  '[CHENGWENKAI]ST201212-168 1731 06122012
                    LUInterest = Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))  '[CHENGWENKAI]ST201212-168 1731 06122012

                Case UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "RECEIPT" Or UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "PAYMENT" Or UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-OFFSET"
                    mLUBalance = mLUBalance + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))


                    mOffSetBal = Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A)) + mLUAddCostBal
                    If mOffSetBal < 0 Then 'means all additional cost is offset
                        mLUAddCostPd = mLUAddCostPd + mLUAddCostBal 'before offset
                        mLUAddCostBal = 0
                        mLUSumBal = mLUSumBal + mOffSetBal
                        mLUSumPd = mLUSumPd + (-1 * mOffSetBal)

                        'LUPrincipal = -1 * mLUSumPd  '[CHENGWENKAI]ST201212-168 1731 06122012
                        'LUInterest = -1 * mLUAddCostPd  '[CHENGWENKAI]ST201212-168 1731 06122012


                        LUPrincipal = mOffSetBal '[CHENGWENKAI]ST201212-168 1731 06122012
                        LUInterest = Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A)) - mOffSetBal '[CHENGWENKAI]ST201212-168 1731 06122012

                    Else
                        mLUAddCostPd = mLUAddCostPd + (-1 * (Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))))
                        mLUAddCostBal = mLUAddCostBal + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))
                        '[CHENGWENKAI]ST201212-168 1731 06122012
                        If mLUAddCostBal > 0 Then
                            LUPrincipal = 0
                            LUInterest = Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))
                        Else
                            LUPrincipal = mLUAddCostPd
                            LUInterest = (Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))) - mLUAddCostBal
                        End If
                        '[CHENGWENKAI]ST201212-168 1731 06122012
                    End If

                Case UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-RTNCHQ"  '[CHENGWENKAI]ST201212-168 1731 06122012
                    mLUBalance = mLUBalance + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))
                    If TTL_LUInterest > 0 Then
                        mLUAddCostPd = mLUAddCostPd + (-1 * (Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))))
                        mLUAddCostBal = mLUAddCostBal + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))

                        LUPrincipal = 0
                        LUInterest = Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A)) - LUPrincipal

                    Else
                        mLUAddCostPd = mLUAddCostPd + (-1 * (Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))))
                        mLUAddCostBal = mLUAddCostBal + Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))

                        mLUSumBal = mLUSumBal - mLUAddCostPd
                        mLUAddCostBal = mLUAddCostBal + mLUAddCostPd
                        LUPrincipal = -1 * mLUAddCostPd
                        LUInterest = Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A)) - LUPrincipal
                    End If

            End Select
            '[CHENGWENKAI]ST201212-168 1731 06122012
            TTL_LUInterest = TTL_LUInterest + LUInterest
            If cls00Connection.UpdateDataZW("update HPLUTR01 set LUSUM_BAL=" & mLUSumBal & ",BALANCE=" & mLUBalance & ",LUADDSUM_BAL=" & mLUAddCostBal & ",Principal_PD=" & LUPrincipal & " ,Interest_PD=" & LUInterest & "   where code=" & GetDsValue(DsTrans, "code", A)) = False Then
                'If cls00Connection.UpdateDataZW("update HPLUTR01 set LUSUM_BAL=" & mLUSumBal & ",BALANCE=" & mLUBalance & ",LUADDSUM_BAL=" & mLUAddCostBal & "   where code=" & GetDsValue(DsTrans, "code", A)) = False Then
                '[CHENGWENKAI/]ST201212-168 1731 06122012
                MsgBox("Recalculate Error !")
            End If
        Next A

        If cls00Connection.UpdateDataZW("update HPLUMS01 set LU_SUMPD=" & mLUSumPd & ",ADDCOST=" & mLUAddCost & ",ADDCOSTPD=" & mLUAddCostPd & "  where " & StrCondition) = False Then
            MsgBox("Recalculate Error !")
        End If

        If cls00Connection.UpdateDataZW("update HPLUMS01 set BALANCE =isnull(LU_SUM,0)-isnull(LU_SUMPD,0)+isnull(ADDCOST,0)-isnull(ADDCOSTPD,0)  where " & StrCondition) = False Then
            MsgBox("Recalculate Error !")
        End If


        DsTemp.Clear()

        DsTemp = cls00Connection.getDataSetZW("select * from HPLUMS01 where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' ")

        If Val(GetDsValue(DsTemp, "BALANCE")) = 0 Then
            If cls00Connection.UpdateDataZW("update HPLUMS01 set Status ='C' where " & StrCondition) = False Then
                MsgBox("Recalculate Error !")
            End If
        ElseIf Val(GetDsValue(DsTemp, "BALANCE")) <> 0 And GetDsValue(DsTemp, "Status") = "C" Then
            If cls00Connection.UpdateDataZW("update HPLUMS01 set Status ='O' where " & StrCondition) = False Then
                MsgBox("Recalculate Error !")
            End If
        End If

        DsTemp.Clear()
        'update last recv date 
        DsTemp = cls00Connection.getDataSetZW("Select top 1 trdate from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' and subclass='RECEIPT'  order by trdate desc ,code desc ")
        If RowCount(DsTemp) > 0 Then
            cls00Connection.UpdateDataZW("update hplums01 set Lastrecv_dt=convert(datetime,'" & CDate(GetDsValue(DsTemp, "trdate")) & "',103) where lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'")
        Else
            cls00Connection.UpdateDataZW("update hplums01 set Lastrecv_dt=NULL where lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'")
        End If
        DsTemp.Clear()
        DsTemp.Dispose()
    End Sub

    Public Sub pRecalculate_LUMS_New(ByVal vLU_AC As String)
        If vLU_AC = "" Then Exit Sub
        Dim StrCondition As String = "   LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' "

        Dim dsHPLUMC01 As New DataSet
        dsHPLUMC01 = cls00Connection.getDataSetZW("select sum(isnull(LU_ADDCOST,0)) As AddCost from HPLUMC01 HPLUMC01 left join " & vpSqlDatabaseZW88 & ".dbo.hpctyp88 hpctyp88 on HPLUMC01.CostType=hpctyp88.Type where hpctyp88.SubClass <> 'LU-JUDGE' and Action='A' AND LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "'")
        Dim A As Double = Val(GetDsValue(dsHPLUMC01, "AddCost"))
        dsHPLUMC01.Clear()
        dsHPLUMC01 = cls00Connection.getDataSetZW("select sum(isnull(LU_ADDCOST,0)) As AddCost from HPLUMC01 HPLUMC01 left join " & vpSqlDatabaseZW88 & ".dbo.hpctyp88 hpctyp88 on HPLUMC01.CostType=hpctyp88.Type where hpctyp88.SubClass <> 'LU-JUDGE' and Action='S' AND LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "'")
        Dim B As Double = Val(GetDsValue(dsHPLUMC01, "AddCost"))
        Dim C As Double = A - B
        dsHPLUMC01.Clear()
        dsHPLUMC01 = cls00Connection.getDataSetZW("select sum(isnull(LU_ADDCOST,0)) As AddCost from HPLUMC01 HPLUMC01 left join " & vpSqlDatabaseZW88 & ".dbo.hpctyp88 hpctyp88 on HPLUMC01.CostType=hpctyp88.Type where hpctyp88.SubClass = 'LU-JUDGE' and LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "'")
        Dim D As Double = Val(GetDsValue(dsHPLUMC01, "AddCost"))
        cls00Connection.UpdateDataZW("update HPLUMS01 set JudgementPrin='" & D & "', TOTALADDCOST='" & C & "' where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' ")

        If cls00Connection.UpdateDataZW("update HPLUMS01 set HP_BAL_HIRE=isnull(HP_LOANAMT,0)+isnull(HP_TERMSCHARGES,0)-isnull(HP_INST_PAID,0)  where " & StrCondition) = False Then
            Throw New Exception("Recalculate Error !")
        End If
        If cls00Connection.UpdateDataZW("update HPLUMS01 set TOTALSHORT= isnull(HP_BAL_HIRE,0) +isnull(TOTALADDCOST,0)  where " & StrCondition) = False Then
            Throw New Exception("Recalculate Error !")
        End If
        If cls00Connection.UpdateDataZW("update HPLUMS01 set LU_SUM=isnull(TOTALSHORT,0)  where " & StrCondition) = False Then
            Throw New Exception("Recalculate Error !")
        End If

        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("select * from HPLUMS01 where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' ")
        If GetDsValue(DsTemp, "status") = "V" Then Exit Sub

        'UPDATE 2 FILELDS TO 0 FOR ALL TRANS
        If cls00Connection.UpdateDataZW("update HPLUTR01 set LUSUM_BAL=0,LUADDSUM_BAL=0 where " & StrCondition) = False Then
            Throw New Exception("Recalculate Error !")
        End If

        'DELETE OPENING
        Dim DsTrans As New DataSet
        DsTrans = cls00Connection.getDataSetZW("select CODE from HPLUTR01 where " & StrCondition & " and COSTTYPE='LU-OPENING' ")
        If RowCount(DsTrans) > 0 Then
            If cls00Connection.UpdateDataZW("DELETE FROM  HPLUTR01 where " & StrCondition & " and COSTTYPE='LU-OPENING' ") = False Then
                Throw New Exception("Recalculate Error !")
            End If
        End If
        DsTrans.Clear() : DsTrans.Dispose()

        'INSERT OPENING
        If RowCount(DsTemp) > 0 Then '[jiancheng] 20130405 ST201304-043
            If cls00Connection.UpdateDataZW("INSERT INTO HPLUTR01(lujudgebal,LU_AC,TRDATE,DUEDATE,COSTTYPE,SUBCLASS,TRREF,DESCRIPTION,DEBITBASE,CREDITBASE,BALANCE,LUSUM_BAL,LUADDSUM_BAL,ENTRYSTAFF,ENTRYDATE,LASTADDEDITSTAFF,LASTADDEDITDATE) VALUES (" &
                                           GetDsValue(DsTemp, "judgementPrin") & ",'" & vLU_AC & "',CONVERT(DATETIME,'" & CDate(GetDsValue(DsTemp, "LUDATE")) & "',103),CONVERT(DATETIME,'" & CDate(GetDsValue(DsTemp, "LUDATE")) & "',103),'LU-OPENING','LU-PRINCIPAL', '" & GetDsValue(DsTemp, "HP_AC") & "','OPENING FOR HP A/C : " & GetDsValue(DsTemp, "HP_AC") & " VEHICLE : " & GetDsValue(DsTemp, "REG_NO") & " " & GetDsValue(DsTemp, "REV") & " LU SUM : " & Val(GetDsValue(DsTemp, "LU_SUM")) & "'," & Val(GetDsValue(DsTemp, "LU_SUM")) & ",0," & Val(GetDsValue(DsTemp, "LU_SUM")) & "," & Val(GetDsValue(DsTemp, "LU_SUM")) & ",0,'SYSTEM-GEN',CONVERT(DATETIME,'" & Now & "',103),'SYSTEM-GEN',CONVERT(DATETIME,'" & Now & "',103) )") = False Then
                Throw New Exception("Recalculate Error !")
            End If
        End If

        'LOOP TRANS RECALCULATE
        Dim mLUJudgeBalance As Double = Val(GetDsValue(DsTemp, "JudgementPrin"))
        Dim mLUJudgeInt As Double = 0
        Dim mLUJudgeIntSum As Double = 0
        Dim mLUBalance As Double = Val(GetDsValue(DsTemp, "LU_SUM"))
        Dim mLUSumBal As Double = Val(GetDsValue(DsTemp, "LU_SUM"))
        Dim mLUAddCostBal As Double = 0

        Dim mLUSumPd As Double = 0
        Dim mLUAddCostPd As Double = 0
        Dim mLUAddCost As Double = 0
        Dim mOffSetBal As Double = 0
        DsTrans = New DataSet
        DsTrans = cls00Connection.getDataSetZW("SELECT * FROM HPLUTR01 where " & StrCondition & " order by trdate ,code ")

        mLUSumPd = 0
        mLUAddCostPd = 0
        mLUAddCost = 0
        mOffSetBal = 0

        Dim LUPrincipal As Double = 0, LUInterest As Double = 0 '[CHENGWENKAI]ST201212-168 1731 06122012
        Dim TTL_LUInterest As Double = 0 '[CHENGWENKAI]ST201212-168 1731 06122012

        Dim DebitCredit As Double = 0
        For A = 0 To RowCount(DsTrans) - 1


            DebitCredit = Val(GetDsValue(DsTrans, "DEBITBASE", A)) - Val(GetDsValue(DsTrans, "CREDITBASE", A))

            Select Case True
                Case UCase(GetDsValue(DsTrans, "COSTTYPE", A)) = "LU-OPENING"
                    Continue For
                Case UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-PRINCIPAL"
                    mLUBalance = mLUBalance + DebitCredit
                    mLUSumBal = mLUSumBal + DebitCredit
                    mLUAddCostBal = mLUAddCostBal

                Case (UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-JUDGE" Or UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-JUDGE-INT" Or UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-ADDSUM" Or UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-ADDINT") And Val(GetDsValue(DsTrans, "DEBITBASE", A)) <> 0
                    mLUBalance = mLUBalance + DebitCredit
                    mLUSumBal = mLUSumBal
                    mLUAddCost = mLUAddCost + DebitCredit
                    If UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-JUDGE" And mLUJudgeBalance >= 0 Then
                        mLUJudgeBalance = mLUJudgeBalance + DebitCredit
                    End If
                    If UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-JUDGE-INT" Then
                        mLUJudgeInt = DebitCredit
                        mLUJudgeIntSum = mLUJudgeIntSum + mLUJudgeInt
                    Else
                        mLUAddCostBal = mLUAddCostBal + DebitCredit
                    End If
                    'handle when debit is 0 and credit got value (negative addsum)
                Case (UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-ADDSUM") And Val(GetDsValue(DsTrans, "DEBITBASE", A)) = 0 And Val(GetDsValue(DsTrans, "CREDITBASE", A)) <> 0
                    mLUBalance = mLUBalance + DebitCredit
                    mLUSumBal = mLUSumBal
                    mLUAddCostBal = mLUAddCostBal + DebitCredit

                    mLUAddCost = mLUAddCost + DebitCredit
                Case UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "RECEIPT" Or UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "PAYMENT" Or UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-OFFSET"
                    mLUBalance = mLUBalance + DebitCredit

                    '  Assume DebitCredit must be -ve (means receive money to offset interest amt first then remaining to offset principal amt)
                    If DebitCredit > 0 Then
                        mLUAddCostBal = mLUAddCostBal + DebitCredit


                    ElseIf DebitCredit < 0 Then
                        mOffSetBal = (-1 * DebitCredit) - mLUAddCostBal

                        If mOffSetBal < 0 Then ' Amt received not enough to offset the full amt of LU ADD SUMBAL
                            mLUAddCostPd = mLUAddCostPd + (-1 * (DebitCredit))

                            mLUSumBal = mLUSumBal
                            mLUAddCostBal = -1 * mOffSetBal
                        ElseIf mOffSetBal >= 0 Then ' Amt received fully offset LU ADD SUMBAL
                            mLUAddCostPd = mLUAddCostPd + mLUAddCostBal 'before offset
                            mLUSumPd = mLUSumPd + mOffSetBal
                            mLUSumBal = mLUSumBal - mOffSetBal
                            If vppLUDidNotOffsetPrincipal <> "" Then
                                If vppLUDidNotOffsetPrincipal = True Then ' if setup is true, dont offset Principal, then late rate base on principal not be changed
                                    mLUSumBal = mLUSumBal + mOffSetBal
                                Else
                                    mLUJudgeBalance = mLUJudgeBalance - mLUJudgeInt
                                    mLUJudgeIntSum = 0
                                End If
                            End If
                            mLUAddCostBal = 0 ' That's why this amt reset to 0
                        End If

                    End If

                Case UCase(GetDsValue(DsTrans, "SUBCLASS", A)) = "LU-RTNCHQ"
                    mLUBalance = mLUBalance + DebitCredit
                    If DebitCredit > 0 Then
                        If mOffSetBal < 0 Then
                            mLUSumBal = mLUSumBal
                            mLUAddCostBal = mLUAddCostBal + DebitCredit

                            mLUAddCostPd = mLUAddCostPd + (-1 * (DebitCredit))
                            'mLUSumPd = mLUSumPd + mOffSetBal
                        ElseIf mOffSetBal > 0 Then

                            mLUSumBal = mLUSumBal + mOffSetBal
                            If vppLUDidNotOffsetPrincipal <> "" Then
                                If vppLUDidNotOffsetPrincipal = True Then
                                    mLUSumBal = mLUSumBal - mOffSetBal
                                End If
                            End If
                            mLUAddCostBal = mLUAddCostBal + DebitCredit - mOffSetBal

                            mLUAddCostPd = mLUAddCostPd - mLUAddCostBal
                            mLUSumPd = mLUSumPd - mOffSetBal
                        End If

                        'ElseIf DebitCredit < 0 Then
                        'mLUAddCostBal = 0

                    End If

            End Select
            'If cls00Connection.UpdateDataZW("update HPLUTR01 set LUSUM_BAL=" & mLUSumBal & ",BALANCE=" & mLUBalance & ",LUADDSUM_BAL=" & mLUAddCostBal & ",Principal_PD=" & LUPrincipal & " ,Interest_PD=" & LUInterest & "   where code=" & GetDsValue(DsTrans, "code", A)) = False Then
            If cls00Connection.UpdateDataZW("update HPLUTR01 set LUSUM_BAL=" & mLUSumBal & ",BALANCE=" & mLUBalance & ",LUADDSUM_BAL=" & mLUAddCostBal & "   where code=" & GetDsValue(DsTrans, "code", A)) = False Then
                '[CHENGWENKAI/]ST201212-168 1731 06122012
                Throw New Exception("Recalculate Error !")
            End If
            'Original version no need involve Legal Fee
            'If vppLUDidNotOffsetPrincipal <> "" And vppLUCalculateJudgementInterest <> "" Then
            '    If vppLUDidNotOffsetPrincipal = False And vppLUCalculateJudgementInterest = True Then
            '        If cls00Connection.UpdateDataZW("update HPLUTR01 set lujudgeint=" & mLUJudgeIntSum & ", lujudgebal=" & mLUJudgeBalance & " where code=" & GetDsValue(DsTrans, "code", A)) = False Then
            '            Throw New Exception("Recalculate Error !")
            '        End If
            '    End If
            'End If
        Next A

        If cls00Connection.UpdateDataZW("update HPLUMS01 set LU_SUMPD=" & mLUSumPd & ",ADDCOST=" & mLUAddCost & ",ADDCOSTPD=" & mLUAddCostPd & "  where " & StrCondition) = False Then
            Throw New Exception("Recalculate Error !")
        End If

        If cls00Connection.UpdateDataZW("update HPLUMS01 set BALANCE =isnull(LU_SUM,0)-isnull(LU_SUMPD,0)+isnull(ADDCOST,0)-isnull(ADDCOSTPD,0)  where " & StrCondition) = False Then
            Throw New Exception("Recalculate Error !")
        End If


        DsTemp.Clear()
        DsTemp = cls00Connection.getDataSetZW("select * from HPLUMS01 where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' ")
        If Val(GetDsValue(DsTemp, "BALANCE")) = 0 Then
            If cls00Connection.UpdateDataZW("update HPLUMS01 set Status ='C' where " & StrCondition) = False Then
                Throw New Exception("Recalculate Error !")
            Else '[jiancheng] 20131203 ST201312-008
                DsTemp.Clear()
                DsTemp = cls00Connection.getDataSetZW("Select top 1 trdate from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' and subclass='RECEIPT'  order by trdate desc ,code desc ")
                If RowCount(DsTemp) > 0 Then
                    cls00Connection.UpdateDataZW("update hplums01 set SettleDt=convert(datetime,'" & CDate(GetDsValue(DsTemp, "trdate")) & "',103) where lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'")
                End If
            End If
        ElseIf Val(GetDsValue(DsTemp, "BALANCE")) <> 0 And GetDsValue(DsTemp, "Status") = "C" Then
            If cls00Connection.UpdateDataZW("update HPLUMS01 set Status ='O' where " & StrCondition) = False Then
                Throw New Exception("Recalculate Error !")
            End If
        End If

        DsTemp.Clear()
        'update last recv date 
        DsTemp = cls00Connection.getDataSetZW("Select top 1 trdate from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' and subclass='RECEIPT'  order by trdate desc ,code desc ")
        If RowCount(DsTemp) > 0 Then
            cls00Connection.UpdateDataZW("update hplums01 set Lastrecv_dt=convert(datetime,'" & CDate(GetDsValue(DsTemp, "trdate")) & "',103) where lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'")
        Else
            cls00Connection.UpdateDataZW("update hplums01 set Lastrecv_dt=NULL where lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'")
        End If
        DsTemp.Clear()
        ' update transaction date to add 1mins, to confim it come out after opening. ( create LU data and receipt data is same date)
        'cls00Connection.UpdateDataZW("update HPLUTR01 set TRDATE = DATEADD(minute,1,TRDATE) where COSTTYPE<>'LU-OPENING' and TRDATE=Convert(datetime,left(Convert(NVarchar, Trdate, 101),10) + ' 00:00:00:000') and lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'", vpConnStrZW)
        DsTemp.Dispose()
    End Sub

    Public Sub VHP01_HPLUMS01_UPDATE(ByVal vLU_AC As String,
                                     ByVal vTRDATE As String,
                                     ByVal vTRREF As String,
                                     ByVal vRECEIPTTYPE As String,
                                     ByVal vRECEIPTID As String,
                                     ByVal vRECEIPTNAME As String,
                                     ByVal vDUEDATE As String,
                                     ByVal vCOSTTYPE As String,
                                     ByVal vSUBCLASS As String,
                                     ByVal vDESCRIPTION As String,
                                     ByVal vDEBITBASE As Double,
                                     ByVal vCREDITBASE As Double,
                                     ByVal vBALANCE As Double,
                                     ByVal vLUSUM_BAL As Double,
                                     ByVal vLUADDSUM_BAL As Double,
                                     ByVal vSOURCEMODULE As String,
                                     ByVal vSOURCEREF As String,
                                     ByVal vENTRYSTAFF As String,
                                     ByVal vENTRYDATE As String,
                                     ByVal vLASTADDEDITSTAFF As String,
                                     ByVal vLASTADDEDITDATE As String,
                                     ByVal vAction As String,
                                     ByVal vDocType As String,
                                     ByVal vAmount As Double,
                                     ByVal vSubCode As String,
                                     ByVal vChqRef As String,
                                     Optional ByVal IsInterest As Boolean = False
                                    )

        'cls05LU.VHP01_HPLUMS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), CDate(""), "", CDate(""), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), 0, 0, 0, 0, 0, "", "", "", "", GetDsValue(pDsDetail, "LastAddEditStaff", I), CDate(GetDsValue(pDsDetail, "LastAddEdit", I)), pAction, Val(GetDsValue(pDsDetail, "ValueBase", I)), "RECV", "LUMS")
        Dim vRsStr As String = ""
        If IsDate(vTRDATE) Then
            vTRDATE = " CONVERT(DateTime,'" & CDate(vTRDATE) & "',103) "
        Else
            vTRDATE = " NULL "
        End If

        If IsDate(vDUEDATE) Then
            vDUEDATE = " CONVERT(DateTime,'" & CDate(vDUEDATE) & "',103) "
        Else
            vDUEDATE = " NULL "
        End If

        If IsDate(vENTRYDATE) Then
            vENTRYDATE = " CONVERT(DateTime,'" & CDate(vENTRYDATE) & "',103) "
        Else
            vENTRYDATE = " NULL "
        End If

        If IsDate(vLASTADDEDITDATE) Then
            vLASTADDEDITDATE = " CONVERT(DateTime,'" & CDate(vLASTADDEDITDATE) & "',103) "
        Else
            vLASTADDEDITDATE = " NULL "
        End If

        If vAction = "R" Then
            Select Case vDocType
                Case "RECV"
                    vRsStr = "DELETE FROM HPLUTR01 " &
                             "WHERE TRREF = '" & vTRREF & "' AND SOURCEMODULE = 'RECV'"
                Case "PAYV"
                    vRsStr = "DELETE FROM HPLUTR01 " &
                           "WHERE TRREF = '" & vTRREF & "' AND SOURCEMODULE = 'PAYV'"
            End Select
            'vRsStr = "DELETE FROM HPLUTR01 " & _
            '                "WHERE LU_AC = '" & vLU_AC & "' AND " & _
            '                "SOURCE = 'ZA'"
        Else
            Dim CreditBase As Double = 0, DebitBase As Double = 0
            Select Case vDocType
                Case "RECV"
                    Select Case vSubCode
                        Case "LUMS"
                            If IsInterest = True Then
                                CreditBase = vCREDITBASE
                                DebitBase = vDEBITBASE
                            Else
                                CreditBase = IIf(vAmount > 0, vAmount, 0)
                                DebitBase = IIf(vAmount <= 0, Math.Abs(vAmount), 0)
                            End If
                    End Select
                Case "PAYV"
                    Select Case vSubCode
                        Case "LUMS"
                            If IsInterest = True Then
                                CreditBase = vCREDITBASE
                                DebitBase = vDEBITBASE
                            Else
                                DebitBase = IIf(vAmount > 0, vAmount, 0)
                                CreditBase = IIf(vAmount <= 0, Math.Abs(vAmount), 0)
                            End If
                    End Select
            End Select

            vRsStr = "INSERT INTO HPLUTR01 " &
                       "(LU_AC, " &
                        "TRDATE, " &
                        "ChequeRef, " &
                        "TRREF, " &
                        "ReceiptType, " &
                        "ReceiptID, " &
                        "ReceiptName, " &
                        "DUEDATE, " &
                        "COSTTYPE, " &
                        "SUBCLASS, " &
                        "DESCRIPTION, " &
                        "DEBITBASE, " &
                        "CREDITBASE, " &
                        "BALANCE, " &
                        "LUSUM_BAL, " &
                        "LUADDSUM_BAL, " &
                        "SOURCEMODULE, " &
                        "SOURCEREF, " &
                        "ENTRYSTAFF, " &
                        "ENTRYDATE, " &
                        "LASTADDEDITSTAFF," &
                        "LASTADDEDITDATE) VALUES "

            vRsStr = vRsStr & "('" & vLU_AC & "" & "'," &
                              " " & vTRDATE & "," &
                              " '" & vChqRef & "" & "'," &
                              " '" & vTRREF & "" & "'," &
                              " '" & vRECEIPTTYPE & "" & "'," &
                              " '" & vRECEIPTID & "" & "'," &
                              " '" & cls00Regional.String_Filter(vRECEIPTNAME) & "" & "'," &
                              " " & vDUEDATE & "," &
                              " '" & vCOSTTYPE & "" & "'," &
                              " '" & vSUBCLASS & "" & "'," &
                              " '" & vDESCRIPTION & "" & "'," &
                              " " & DebitBase & "," &
                              " " & CreditBase & "," &
                              " " & vBALANCE & "," &
                              " " & vLUSUM_BAL & "," &
                              " " & vLUADDSUM_BAL & "," &
                              "'" & vSOURCEMODULE & "'," &
                              "'" & vSOURCEREF & "'," &
                              "'" & vENTRYSTAFF & "'," &
                              " " & vENTRYDATE & "," &
                              "'" & vLASTADDEDITSTAFF & "'," &
                              " " & vLASTADDEDITDATE & ")"
        End If

        If cls00Connection.UpdateDataZW(vRsStr) = False Then
            Throw New Exception("insert into transaction error !")
        End If
        ' update transaction date to add 1mins, to confim it come out after opening. ( create LU data and receipt data is same date)
        cls00Connection.UpdateDataZW("update HPLUTR01 set TRDATE = DATEADD(minute,1,TRDATE) where COSTTYPE<>'LU-OPENING' and TRDATE=Convert(datetime,left(Convert(NVarchar, Trdate, 101),10) + ' 00:00:00:000') and lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'", vpConnStrZW)
    End Sub

    Public Function pCalc_IntIncurred4Date(ByVal vLu_ac As String, ByVal vDate As Date, ByVal LateRatePct As Double, Optional ByRef Description As String = "") As Double
        pCalc_IntIncurred4Date = 0
        If vLu_ac = "" Then Exit Function
        Dim ds As New DataSet, dsTrans As New DataSet, LU_SUMBAL As Double = 0
        Dim MaxTrDate As Date = Nothing, BetweenDays As Integer = 0
        ds = cls00Connection.getDataSetZW("Select * from HPLUMS01 where lu_ac='" & cls00Regional.String_Filter(vLu_ac) & "'")
        'LateRatePct = Val(GetDsValue(ds, "LateRatePct"))
        If RowCount(ds) > 0 Then '[JIANCHENG] 20130405 ST201304-043
            LU_SUMBAL = Val(GetDsValue(ds, "LU_SUM"))
            If IsDate(GetDsValue(ds, "LUDATE")) Then MaxTrDate = CDate(GetDsValue(ds, "LUDATE"))
        End If
        'GET MaxTrDate
        dsTrans = cls00Connection.getDataSetZW("Select top 1 trdate from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "' and subclass='LU-ADDINT'  order by trdate desc ,code desc ")
        If RowCount(dsTrans) > 0 AndAlso IsDate(GetDsValue(dsTrans, "trdate")) Then
            MaxTrDate = CDate(GetDsValue(dsTrans, "trdate"))
        Else
            dsTrans.Clear()
            dsTrans = cls00Connection.getDataSetZW("Select trdate from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "' and costtype='LU-OPENING' ")
            If RowCount(dsTrans) > 0 AndAlso IsDate(GetDsValue(dsTrans, "trdate")) Then
                MaxTrDate = CDate(GetDsValue(dsTrans, "trdate"))
            End If
        End If
        dsTrans.Clear()
        'GET LU_SUMBAL
        dsTrans = cls00Connection.getDataSetZW("Select top 1 ISNULL(LUSUM_BAL,0) AS LMB  from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "'  order by trdate desc ,code desc ")
        If RowCount(dsTrans) > 0 Then
            LU_SUMBAL = Val(GetDsValue(dsTrans, "LMB"))
        End If
        dsTrans.Clear()

        BetweenDays = DateDiff(DateInterval.Day, MaxTrDate, vDate)
        pCalc_IntIncurred4Date = ((LateRatePct / 100) / 365) * BetweenDays * LU_SUMBAL

        Description = "ADD: LATE PAYMENT INTEREST " & Format2Num(LateRatePct, 4) & "% ON $" & Format2Num(LU_SUMBAL) & "(" & BetweenDays & "DAY(S))"
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function pCalc_JudgeIntIncurred4Date(ByVal vLu_ac As String, ByVal vDate As Date, ByVal LateRatePct As Double, Optional ByRef Description As String = "") As Double
        pCalc_JudgeIntIncurred4Date = 0
        If vLu_ac = "" Then Exit Function
        Dim ds As New DataSet, dsTrans As New DataSet, LU_SUMBAL As Double = 0
        Dim MaxTrDate As Date = Nothing, BetweenDays As Integer = 0
        ds = cls00Connection.getDataSetZW("Select * from HPLUMS01 where lu_ac='" & cls00Regional.String_Filter(vLu_ac) & "'")
        If RowCount(ds) > 0 Then
            LU_SUMBAL = Val(GetDsValue(ds, "LU_SUM"))
            If IsDate(GetDsValue(ds, "LUDATE")) Then MaxTrDate = CDate(GetDsValue(ds, "LUDATE"))
        End If
        'GET MaxTrDate
        dsTrans = cls00Connection.getDataSetZW("Select top 1 trdate from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "' and subclass='LU-JUDGE-INT'  order by trdate desc ,code desc ")
        If RowCount(dsTrans) > 0 Then
            If IsDate(GetDsValue(dsTrans, "trdate")) Then
                MaxTrDate = CDate(GetDsValue(dsTrans, "trdate"))
            Else
            End If
        Else
        End If
        dsTrans.Clear()
        'GET LU_SUMBAL
        'dsTrans = cls00Connection.getDataSetZW("Select top 1 ISNULL(LUSUM_BAL,0) AS LMB  from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "' and subclass='LU-JUDGE-INT'  order by trdate desc ,code desc ")
        'If RowCount(dsTrans) > 0 Then
        '    LU_SUMBAL = Val(GetDsValue(dsTrans, "LMB"))
        'End If
        'dsTrans.Clear()

        BetweenDays = DateDiff(DateInterval.Day, MaxTrDate, vDate)
        If vppLUDidNotOffsetPrincipal <> "" Then
            If vppLUDidNotOffsetPrincipal = True Then
                BetweenDays = BetweenDays + 1
            End If
        End If
        LateRatePct = Val(GetDsValue(ds, "JudgementInt"))
        LU_SUMBAL = Val(GetDsValue(ds, "JudgementPrin"))
        pCalc_JudgeIntIncurred4Date = ((LateRatePct / 100) / 365) * BetweenDays * LU_SUMBAL

        Description = "JUDGEMENT: LATE PAYMENT INTEREST " & Format2Num(LateRatePct, 4) & "% ON $" & Format2Num(LU_SUMBAL) & "(" & BetweenDays & "DAY(S))"
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function Get1stLUJUDGEINT()
        Dim costType = cls00Connection.getDataSetZW88("select top 1 * from HPCTYP88 where SubClass = 'LU-JUDGE-INT'")
        If RowCount(costType) > 0 Then
            costType.Dispose()
            Return GetDsValue(costType, "Type")
        End If
        costType.Dispose()
        Return ""
    End Function

    Public Sub pLumsUpdateReverse(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal I As Integer)
        Dim Desc As String = "", IntAmt As Double = 0

        If Not (UCase(GetDsValue(pDsHeader, "paymenttype")) = "GIRO" And cls05HP.IsReturnCheque(Val(GetDsValue(pDsHeader, "appliedbase")), GetDsValue(pDsHeader, "cheque"))) Then ' RETURN CHEQUE NOT INSERT INTEREST RECORD
            IntAmt = pCalc_IntIncurred4Date(GetDsValue(pDsDetail, "RefType", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), Val(GetDsValue(pDsDetail, "LTE_PCT", I)), Desc)
            'for interest
            If IntAmt <> 0 And CheckExist(GetDsValue(pDsDetail, "RefType", I), CDate(GetDsValue(pDsHeader, "ReceiptDate"))) = False Then
                'ST201211-149 Terry 26/11/2012 Add Type, ID, NAME
                cls05LU.VHP01_HPLUMS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "LU_NextDueDate", I), "LU-LATEINT", "LU-ADDINT", Desc, IntAmt, 0, 0, 0, 0, "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "staffid"), GetDsValue(pDsHeader, "EntryDate"), GetDsValue(pDsHeader, "LastAddEditStaff"), GetDsValue(pDsHeader, "LastAddEdit"), pAction, "RECV", 0, "LUMS", GetDsValue(pDsHeader, "Cheque"), True)
                If vppLUCalculateJudgementInterest <> "" Then
                    If vppLUCalculateJudgementInterest = True Then
                        IntAmt = pCalc_JudgeIntIncurred4Date(GetDsValue(pDsDetail, "RefType", I), CDate(GetDsValue(pDsHeader, "ReceiptDate")), 0, Desc)
                        cls05LU.VHP01_HPLUMS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "LU_NextDueDate", I), Get1stLUJUDGEINT, "LU-JUDGE-INT", Desc, IntAmt, 0, 0, 0, 0, "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "staffid"), GetDsValue(pDsHeader, "EntryDate"), GetDsValue(pDsHeader, "LastAddEditStaff"), GetDsValue(pDsHeader, "LastAddEdit"), pAction, "RECV", 0, "LUMS", GetDsValue(pDsHeader, "Cheque"), True)
                    End If
                End If
                'Finished
            End If
        End If

        'for applidebase
        'ST201211-149 Terry 26/11/2012 Add Type, ID, NAME
        cls05LU.VHP01_HPLUMS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "LU_NextDueDate", I), GetDsValue(pDsDetail, "ItemCode", I), GetDsValue(pDsDetail, "ITEMSUBCODE", I), GetDsValue(pDsDetail, "Description", I), 0, 0, 0, 0, 0, "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "staffid"), GetDsValue(pDsHeader, "EntryDate"), GetDsValue(pDsHeader, "LastAddEditStaff"), GetDsValue(pDsHeader, "LastAddEdit"), pAction, "RECV", Val(GetDsValue(pDsDetail, "AppliedBase", I)), "LUMS", GetDsValue(pDsHeader, "Cheque"))
        'Finished

        'FOR PAYMENT TYPE IS GIRO AND RETURN CHEQUE
        '(THIS ISINTEREST OPTIONS=TURE MEANS THE VALUE IS USE PASSING VALUE NO NEED TO  CHANGE +/-, NOT MEANS THIS IS INTEREST)
        'If GetDsValue(pDsHeader, "PAYMENTTYPE") = "GIRO" Then
        If UCase(GetDsValue(pDsHeader, "paymenttype")) = "GIRO" And cls05HP.IsReturnCheque(Val(GetDsValue(pDsHeader, "appliedbase")), GetDsValue(pDsHeader, "cheque")) Then
            'ST201211-149 Terry 26/11/2012 Add Type, ID, NAME
            cls05LU.VHP01_HPLUMS01_UPDATE(GetDsValue(pDsDetail, "RefType", I), GetDsValue(pDsHeader, "ReceiptDate"), GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "ContactType"), GetDsValue(pDsHeader, "CustomerCode"), GetDsValue(pDsHeader, "ReceiptFrom"), GetDsValue(pDsDetail, "LU_NextDueDate", I), "LU-GIRO-R", "LU-ADDSUM", "BOUNCED GIRO CHARGES", GSGIROBounceChg, 0, 0, 0, 0, "RECV", GetDsValue(pDsHeader, "VoucherNumber"), GetDsValue(pDsHeader, "staffid"), GetDsValue(pDsHeader, "EntryDate"), GetDsValue(pDsHeader, "LastAddEditStaff"), GetDsValue(pDsHeader, "LastAddEdit"), pAction, "RECV", 0, "LUMS", GetDsValue(pDsHeader, "Cheque"), True)
            'Finished
        End If


        If pAction = "U" Then
            If IsDate(GetDsValue(pDsDetail, "LU_NextDueDate", I)) Then
                cls00Connection.UpdateDataZW("update hplums01 set LastNextDueDate=NextDue_dt where lu_ac='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'") 'for save nextduedate before this update 
                cls00Connection.UpdateDataZW("update hplums01 set NextDue_dt=convert(datetime,'" & CDate(GetDsValue(pDsDetail, "LU_NextDueDate", I)) & "',103) where lu_ac='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
            End If
        Else
            cls00Connection.UpdateDataZW("update hplums01 set NextDue_dt=LastNextDueDate where lu_ac='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'")
        End If
        cls00Connection.UpdateDataZW("update HPLUTR01 set TRDATE = DATEADD(minute,1,TRDATE) where COSTTYPE<>'LU-OPENING' and TRDATE=Convert(datetime,left(Convert(NVarchar, Trdate, 101),10) + ' 00:00:00:000') and lu_ac='" & cls00Regional.String_Filter(GetDsValue(pDsDetail, "RefType", I)) & "'", vpConnStrZW)
    End Sub

    Private Function CheckExist(ByVal Lu_ac As String, TrDate As Date) As Boolean
        CheckExist = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW("select * from HPLUTR01 where lu_ac='" & cls00Regional.String_Filter(Lu_ac) & "' and trdate=convert(datetime,'" & TrDate & "',103) and SUBCLASS='LU-ADDINT' ")
        If RowCount(ds) > 0 Then
            CheckExist = True
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Sub pGenInsertTrans(ByVal vLU_AC As String)
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("SELECT * FROM HPLUMS01 WHERE LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' ")
        If RowCount(DsTemp) <= 0 Then Exit Sub
        Dim dsTrans As New DataSet, MaxTrDate As Date = CDate(GetDsValue(DsTemp, "LUDATE")), LU_SUMBAL As Double = Val(GetDsValue(DsTemp, "LU_SUM"))
        Dim LateRatePct As Double = Val(GetDsValue(DsTemp, "LateRatePct")), BetweenDays As Integer = 0
        'GET MaxTrDate
        dsTrans = cls00Connection.getDataSetZW("Select top 1 trdate from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "' and subclass='LU-ADDINT'  order by trdate desc ,code desc ")
        If RowCount(dsTrans) > 0 Then
            If IsDate(GetDsValue(dsTrans, "trdate")) Then MaxTrDate = CDate(GetDsValue(dsTrans, "trdate"))
        End If
        dsTrans.Clear()
        If MaxTrDate.Date >= Now.Date Then Exit Sub

        'GET LU_SUMBAL
        dsTrans = cls00Connection.getDataSetZW("Select top 1 ISNULL(LUSUM_BAL,0) AS LMB  from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLU_AC) & "'  order by trdate desc ,code desc ")
        If RowCount(dsTrans) > 0 Then LU_SUMBAL = Val(GetDsValue(dsTrans, "LMB"))
        dsTrans.Clear()

        If LateRatePct = 0 Then LateRatePct = cls05ZWheels.P0rate(GetDsValue(DsTemp, "FINANCE"), "N", "N", MaxTrDate)
        BetweenDays = DateDiff(DateInterval.Day, MaxTrDate, Now.Date)
        Dim INTERESTAMT As Double = (LU_SUMBAL * (LateRatePct / 100)) / 365 * BetweenDays
        Dim Description As String = "ADD: LATE PAYMENT INTEREST " & Format2Num(LateRatePct, 4) & "% ON $" & Format2Num(LU_SUMBAL) & "(" & BetweenDays & "DAY(S))"


        Dim vRsStr As String = "INSERT INTO HPLUTR01 (LU_AC, TRDATE, TRREF, " &
                                                "DUEDATE, COSTTYPE,SUBCLASS,DESCRIPTION, " &
                                                "DEBITBASE, CREDITBASE, BALANCE, LUSUM_BAL, " &
                                                "LUADDSUM_BAL, SOURCEMODULE, SOURCEREF, " &
                                                "ENTRYSTAFF, ENTRYDATE, LASTADDEDITSTAFF,LASTADDEDITDATE) VALUES ('" & vLU_AC & "" & "'," &
                                              " CONVERT(DATETIME,'" & Now.Date & "',103)," &
                                              " '" & "" & "" & "'," &
                                              " " & " NULL " & "," &
                                              " '" & "LU-LATEINT" & "" & "'," &
                                              " '" & "LU-ADDINT" & "" & "'," &
                                              " '" & Description & "" & "'," &
                                              " " & INTERESTAMT & "," &
                                              " " & "0" & "," &
                                              " " & "0" & "," &
                                              " " & "0" & "," &
                                              " " & "0" & "," &
                                              "'" & "GENERATE" & "'," &
                                              "'" & "GENERATE" & "'," &
                                              "'" & vpStaffId & "'," &
                                              " CONVERT(DATETIME,'" & Now.Date & "',103)," &
                                              "'" & vpStaffId & "'," &
                                              " CONVERT(DATETIME,'" & Now.Date & "',103))"

        If cls00Connection.UpdateDataZW(vRsStr) = False Then
            MsgBox("insert into transaction error !")
        End If
        cls00Connection.UpdateDataZW("UPDATE HPLUMS01 SET LastComputedPrincipal=" & LU_SUMBAL & " ,LastComputedInterest=" & INTERESTAMT & " ,LastComputedFromDate=CONVERT(DATETIME,'" & MaxTrDate.Date & "',103),LastComputedToDate=CONVERT(DATETIME,'" & Now.Date & "',103) WHERE LU_AC='" & vLU_AC & "' ")
        If vppLUCalculateJudgementInterest <> "" Then
            If vppLUCalculateJudgementInterest = True Then
                Description = "JUDGE: LATE PAYMENT JUDGEMENT INTEREST " & Format2Num(GetDsValue(DsTemp, "JudgementInt"), 4) & "% ON $" & Format2Num(GetDsValue(DsTemp, "JudgementPrin")) & "(" & BetweenDays & "DAY(S))"
                INTERESTAMT = (Val(GetDsValue(DsTemp, "JudgementPrin")) * (Val(GetDsValue(DsTemp, "JudgementInt")) / 100)) / 365 * BetweenDays
                Dim vJudgementInterestStr As String = "INSERT INTO HPLUTR01 (LU_AC, TRDATE, TRREF, " &
                                                "DUEDATE, COSTTYPE,SUBCLASS,DESCRIPTION, " &
                                                "DEBITBASE, CREDITBASE, BALANCE, LUSUM_BAL, " &
                                                "LUADDSUM_BAL, SOURCEMODULE, SOURCEREF, " &
                                                "ENTRYSTAFF, ENTRYDATE, LASTADDEDITSTAFF,LASTADDEDITDATE) VALUES ('" & vLU_AC & "" & "'," &
                          " CONVERT(DATETIME,'" & Now.Date & "',103)," &
                          " '" & "" & "" & "'," &
                          " " & " NULL " & "," &
                          " '" & Get1stLUJUDGEINT() & "" & "'," &
                          " '" & "LU-JUDGE-INT" & "" & "'," &
                          " '" & Description & "" & "'," &
                          " " & INTERESTAMT & "," &
                          " " & "0" & "," &
                          " " & "0" & "," &
                          " " & "0" & "," &
                          " " & "0" & "," &
                          "'" & "GENERATE" & "'," &
                          "'" & "GENERATE" & "'," &
                          "'" & vpStaffId & "'," &
                          " CONVERT(DATETIME,'" & Now.Date & "',103)," &
                          "'" & vpStaffId & "'," &
                          " CONVERT(DATETIME,'" & Now.Date & "',103))"
                If cls00Connection.UpdateDataZW(vJudgementInterestStr) = False Then
                    MsgBox("insert into transaction error !")
                End If
            End If
        End If
        Call cls05LU.pRecalculate_LUMS_New(vLU_AC)
    End Sub

    Public Function pGetLastTransaction(ByVal vLu_ac As String) As String
        pGetLastTransaction = ""
        Dim dsTrans As New DataSet
        dsTrans = cls00Connection.getDataSetZW("Select top 1 code  from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "'  order by trdate desc ,code desc ")
        If RowCount(dsTrans) <= 0 Then
            Exit Function
        End If
        pGetLastTransaction = Val(GetDsValue(dsTrans, "code"))
        dsTrans.Clear()
        dsTrans.Dispose()
    End Function

    Public Function pGetLastTransactionSumBalAmtNotThisRecv(ByVal vLu_ac As String, ByVal vouchernumber As String) As Double
        pGetLastTransactionSumBalAmtNotThisRecv = 0
        Dim dsTrans As New DataSet, TransCode As Integer = 0

        dsTrans = cls00Connection.getDataSetZW("Select TOP 1 code from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "' and Sourceref='" & cls00Regional.String_Filter(vouchernumber) & "'  AND (SUBCLASS='RECEIPT' or SUBCLASS='LU-RTNCHQ') order by trdate desc ,code desc ")
        If RowCount(dsTrans) <= 0 Then Exit Function
        TransCode = Val(GetDsValue(dsTrans, "code"))
        dsTrans.Clear()

        dsTrans = cls00Connection.getDataSetZW("Select SUBCLASS from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "' and code=" & TransCode & " ")
        Dim IsReturnCheque As Boolean = IIf(GetDsValue(dsTrans, "SUBCLASS") = "LU-RTNCHQ", True, False)
        dsTrans.Clear()

        If IsReturnCheque = False Then
            dsTrans = cls00Connection.getDataSetZW("Select top 1 luaddsum_bal from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "' and code<" & TransCode & " AND ISNULL(COSTTYPE,'')<>'LU-OPENING' order by trdate desc ,code desc ")
            If RowCount(dsTrans) > 0 Then
                pGetLastTransactionSumBalAmtNotThisRecv = Val(GetDsValue(dsTrans, "luaddsum_bal"))
            End If
        Else
            dsTrans = cls00Connection.getDataSetZW("Select top 1 luaddsum_bal from HPLUTR01 where LU_AC='" & cls00Regional.String_Filter(vLu_ac) & "' and code=" & TransCode & " AND ISNULL(COSTTYPE,'')<>'LU-OPENING' order by trdate desc ,code desc ")
            If RowCount(dsTrans) > 0 Then
                pGetLastTransactionSumBalAmtNotThisRecv = Val(GetDsValue(dsTrans, "luaddsum_bal"))
            End If
        End If

        dsTrans.Clear()
        dsTrans.Dispose()
    End Function

    Public Sub pDueDate(ByVal vLU_AC As String, ByVal vModule As String)
        If vLU_AC = "" Then Exit Sub
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW("Select * from HPLUMS01 where lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'")
        If RowCount(ds) <= 0 Then Exit Sub
        Select Case vModule
            Case "RECV"
                Dim vMonth As Integer = 0
                If Val(GetDsValue(ds, "MONTHLY")) <> 0 Then
                    vMonth = Math.Round(Val(GetDsValue(ds, "LU_SUMPD")) / Val(GetDsValue(ds, "MONTHLY")), 0)
                    If vMonth <> 0 Then
                        If cls00Connection.UpdateDataZW("Update HPLUMS01 set NO_INSPD='" & vMonth & "' where lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'") = False Then
                            Throw New Exception("Update Error !")
                        End If
                    End If
                End If

                If IsDate(GetDsValue(ds, "FirstInstDt")) Then
                    If cls00Connection.UpdateDataZW("Update HPLUMS01 set NEXTDUE_DT=Convert(datetime,'" & CDate(GetDsValue(ds, "FirstInstDt")).AddMonths(vMonth) & "',103) where lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'") = False Then
                        Throw New Exception("Update Error !")
                    End If
                Else
                    Dim vFirstInstDt As Date
                    Dim luDate As Date = CDate(GetDsValue(ds, "LUDATE"))

                    If Format2Value(GetDsValue(ds, "Prom_MthDay")) = 0 Then
                        vFirstInstDt = luDate
                    Else
                        vFirstInstDt = DateSerial(luDate.Year, 1, Format2Value(GetDsValue(ds, "Prom_MthDay"))).AddMonths(luDate.Month - 1)
                    End If
                    If cls00Connection.UpdateDataZW("Update HPLUMS01 set NEXTDUE_DT=Convert(datetime,'" & vFirstInstDt.AddMonths(vMonth) & "',103) where lu_ac='" & cls00Regional.String_Filter(vLU_AC) & "'") = False Then
                        Throw New Exception("Update Error !")
                    End If
                End If
            Case "PAYV"
        End Select

        ds.Clear()
        ds.Dispose()
    End Sub

#End Region

#Region "ACCRUAL BASED"

    Public Sub Accrual_ARINUpdate(ByVal voucherNumber As String, ByVal amount As Decimal, ByVal refType As String, ByVal itemConde As String, ByVal itemSubCode As String,
                                  ByVal receiptDate As Date, ByVal desc As String, ByVal headCode As Decimal, ByVal detCode As Decimal, ByVal docuSubType As String)
        Dim isNeedRecalculate As Boolean = True
        Dim transSeq As Decimal = vppLUTransSeqAddnAR
        If docuSubType.Equals("LU-MASTER") Then
            isNeedRecalculate = False
            transSeq = -1
        End If

        Call accrual_accountUpdate(refType, "ARIN", voucherNumber, headCode, itemSubCode, detCode, amount, itemConde, itemSubCode, receiptDate, desc, isNeedRecalculate, transSeq, False)
    End Sub

    Public Sub Accrual_RecvUpdate(ByVal voucherNumber As String, ByVal amount As Decimal, ByVal refType As String, ByVal itemCode As String, ByVal itemSubCode As String,
                                  ByVal receiptDate As Date, ByVal desc As String, ByVal headCode As Decimal, ByVal detCode As Decimal)
        Call accrual_accountUpdate(refType, "RECV", voucherNumber, headCode, itemSubCode, detCode, amount, itemCode, itemSubCode, receiptDate, desc, True, vppLUTransSeqRecv, False)
    End Sub

    Public Sub Accrual_ReturnRecvUpdate(ByVal voucherNumber As String, ByVal amount As Decimal, ByVal refType As String, ByVal itemCode As String, ByVal itemSubCode As String,
                                        ByVal receiptDate As Date, ByVal desc As String, ByVal headCode As Decimal, ByVal detCode As Decimal, ByVal docuID As String)
        Call accrual_accountUpdate(refType, "RECV", voucherNumber, headCode, itemSubCode, detCode, amount, itemCode, itemSubCode, receiptDate, desc, False, vppLUTransSeqRecv, True)
        cls00Connection.UpdateDataZW("UPDATE HPLUTR01 SET IsInvalid=1 WHERE DocuType='RECV' And DocuID='" & cls00Regional.String_Filter(docuID) & "'")
        Call accrual_recalculateReturnTrans(receiptDate, refType, docuID)
    End Sub

    ' need change to use detail, and remove recalculate
    Private Sub accrual_accountUpdate(ByVal lu_ac As String, ByVal docuType As String, ByVal docuID As String, ByVal docuCode As Decimal, ByVal docuSubType As String, ByVal docuSubID As String,
                                      ByVal amount As Decimal, ByVal costType As String, ByVal subClass As String, ByVal acctDate As Date, ByVal desc As String,
                                      ByVal isNeedRecalculate As Boolean, ByVal transSeq As Decimal, ByVal isInvalid As Boolean)

        Call accrual_accountReverse(lu_ac, docuType, docuID, docuSubID, acctDate, False)

        cls00Connection.UpdateDataZW("INSERT INTO [HPLUTR01](LU_AC, TrDate, CostType, SubClass, Description, EntryStaff, EntryDate, LastAddEditStaff, LastAddEditDate, amount, TransSeq, DocuType, DocuID, DocuCode, DocuSubType, DocuSubID, IsInvalid) 
                                      Values('" & cls00Regional.String_Filter(lu_ac) & "', CONVERT(DATETIME, '" & acctDate.ToString("dd/MM/yyyy") & "', 103), '" & cls00Regional.String_Filter(costType) & "', '" & cls00Regional.String_Filter(subClass) & "', '" & cls00Regional.String_Filter(desc) & "', 
                                      'GENERATE', GETDATE(), 'GENERATE', GETDATE(), " & amount & ", " & transSeq & ", '" & cls00Regional.String_Filter(docuType) & "', '" & cls00Regional.String_Filter(docuID) & "', " & docuCode & ", '" & cls00Regional.String_Filter(docuSubType) & "', '" & cls00Regional.String_Filter(docuSubID) & "', " & IIf(isInvalid, 1, 0) & ")")

        If isNeedRecalculate Then
            Call Accrual_Recalculate(lu_ac, acctDate)
        End If
    End Sub

    Public Sub Accrual_ARINReverse(ByVal refType As String, ByVal voucherNumber As String, ByVal itemSubCode As String, ByVal salesDate As Date, ByVal docuSubType As String, ByVal detCode As Decimal)
        Call accrual_accountReverse(refType, "ARIN", voucherNumber, detCode, salesDate, Not docuSubType.Equals("LU-MASTER"))
    End Sub

    Public Sub Accrual_RecvReverse(ByVal refType As String, ByVal voucherNumber As String, ByVal itemSubCode As String, ByVal receiptDate As Date, ByVal detCode As Decimal)
        Call accrual_accountReverse(refType, "RECV", voucherNumber, detCode, receiptDate, True)
    End Sub

    Public Sub Accrual_ReturnRecvReverse(ByVal refType As String, ByVal voucherNumber As String, ByVal itemSubCode As String, ByVal receiptDate As Date, ByVal detCode As Decimal, ByVal docuID As String)
        cls00Connection.UpdateDataZW("UPDATE HPLUTR01 SET IsInvalid=0 WHERE DocuType='RECV' And DocuID='" & cls00Regional.String_Filter(docuID) & "'")
        Call accrual_accountReverse(refType, "RECV", voucherNumber, detCode, receiptDate, False)
        Call accrual_recalculateReturnTrans(receiptDate, refType, docuID)
    End Sub

    Private Sub accrual_accountReverse(ByVal lu_ac As String, ByVal docuType As String, ByVal docuID As String, ByVal docuSubID As String, ByVal acctDate As Date, ByVal isNeedRecalculate As Boolean)

        cls00Connection.UpdateDataZW("DELETE FROM [HPLUTR01] WHERE LU_AC='" & cls00Regional.String_Filter(lu_ac) & "' AND DocuType='" & cls00Regional.String_Filter(docuType) & "' AND DocuID='" & cls00Regional.String_Filter(docuID) & "' AND DocuSubID='" & cls00Regional.String_Filter(docuSubID) & "'")

        If isNeedRecalculate Then
            Call Accrual_Recalculate(lu_ac, acctDate)
        End If

    End Sub

    Private Sub accrual_recalculateReturnTrans(ByVal returnReceiptDate As Date, ByVal refType As String, ByVal originalReceiptVoucherNumber As String)
        Dim minTrDate As Date = returnReceiptDate
        Dim origReceiptDate As String = cls00Common.pGetFiledValue("m02Recv", "ReceiptDate", "VoucherNumber", originalReceiptVoucherNumber, vpConnStr)
        If IsDate(origReceiptDate) AndAlso CDate(origReceiptDate) < minTrDate Then
            minTrDate = CDate(origReceiptDate)
        End If
        Call Accrual_Recalculate(refType, minTrDate)
    End Sub

    Public Sub Accrual_Recalculate(ByVal lu_ac As String, ByVal fromDate As Date)

        Dim luPrincipal As Decimal = 0, addnPrincipal As Decimal = 0, legalPrincipal As Decimal = 0
        Dim luIntRate As Decimal = 0, addnIntRate As Decimal = 0, legalIntRate As Decimal = 0
        Dim luInterest As Decimal = 0, addnInterest As Decimal = 0, legalInterest As Decimal = 0
        Dim preRecvDate As Date = Date.MinValue

        ' Set LU Info
        Using dsTmp As DataSet = cls00Connection.getDataSetZW("SELECT * FROM [HPLUMS01] WHERE LU_AC='" & cls00Regional.String_Filter(lu_ac) & "'")
            If RowCount(dsTmp) <= 0 Then Exit Sub

            luIntRate = Val(GetDsValue(dsTmp, "LateRatePct")) / 100
            addnIntRate = Val(GetDsValue(dsTmp, "LateRateAddnPct")) / 100
            legalIntRate = Val(GetDsValue(dsTmp, "JudgementInt")) / 100

            preRecvDate = CDate(GetDsValue(dsTmp, "FirstInstDt"))
            If fromDate = Date.MinValue Then
                fromDate = preRecvDate
            End If
        End Using

        ' Set Last Trans Info
        Using dsTmp As DataSet = cls00Connection.getDataSetZW("SELECT TOP 1 * FROM [HPLUTR01] WHERE LU_AC='" & cls00Regional.String_Filter(lu_ac) & "' And TrDate<CONVERT(DATETIME, '" & fromDate.ToString("dd/MM/yyyy") & "', 103) ORDER BY TrDate DESC, TransSeq DESC, Code DESC")
            If RowCount(dsTmp) > 0 Then
                luPrincipal = Val(GetDsValue(dsTmp, "LUSum_Bal"))
                addnPrincipal = Val(GetDsValue(dsTmp, "LUAddSum_Bal"))
                legalPrincipal = Val(GetDsValue(dsTmp, "LuJudgeBal"))

                luInterest = Val(GetDsValue(dsTmp, "LUSumInt_Bal"))
                addnInterest = Val(GetDsValue(dsTmp, "LUAddSumInt_Bal"))
                legalInterest = Val(GetDsValue(dsTmp, "LUJudgeInt_Bal"))

                preRecvDate = CDate(GetDsValue(dsTmp, "TrDate"))
            End If
        End Using

        ' Loop Trans after fromDate for recalculate
        Using dsTmp As DataSet = cls00Connection.getDataSetZW("SELECT * FROM [HPLUTR01] WHERE LU_AC='" & cls00Regional.String_Filter(lu_ac) & "' And TrDate>=CONVERT(DATETIME, '" & fromDate.ToString("dd/MM/yyyy") & "', 103) ORDER BY TrDate, TransSeq, Code")
            For i = 0 To RowCount(dsTmp) - 1
                Dim trDate As Date = CDate(GetDsValue(dsTmp, "TrDate", i))
                Dim isInvalid As Boolean = IIf(GetDsValue(dsTmp, "IsInvalid", i) = "", False, GetDsValue(dsTmp, "IsInvalid", i))

                Call accrual_calculateTrans(Val(GetDsValue(dsTmp, "Code", i)), Val(GetDsValue(dsTmp, "Amount", i)), preRecvDate, trDate, GetDsValue(dsTmp, "SubClass", i), isInvalid,
                                            luPrincipal, luIntRate, luInterest, addnPrincipal, addnIntRate, addnInterest, legalPrincipal, legalIntRate, legalInterest)

                preRecvDate = trDate
            Next
        End Using

        Call accrual_setLUMasterInfo(lu_ac)

    End Sub

    Private Sub accrual_getInterestIncurred(ByVal fromDate As Date, ByVal toDate As Date,
                                            ByVal luPrincipal As Decimal, ByVal luInterestRate As Decimal, ByRef luInterest As Decimal,
                                            ByVal addnPrincipal As Decimal, ByVal addnInterestRate As Decimal, ByRef addnInterest As Decimal,
                                            ByVal legalPrincipal As Decimal, ByVal legalInterestRate As Decimal, ByRef legalInterest As Decimal)

        Dim interestDays As Decimal = DateDiff(DateInterval.Day, fromDate, toDate)
        If interestDays <= 0 Then Exit Sub

        luInterest = Math.Round(luPrincipal * luInterestRate * interestDays / 365, 2)
        addnInterest = Math.Round(addnPrincipal * addnInterestRate * interestDays / 365, 2)
        legalInterest = Math.Round(legalPrincipal * legalInterestRate * interestDays / 365, 2)
    End Sub

    Private Sub accrual_getARINPrincipalIncurred(ByVal subClass As String, ByVal amount As Decimal, ByRef luPrincipal As Decimal, ByRef addnPrincipal As Decimal, ByRef legalPrincipal As Decimal)

        Select Case subClass
            Case "LU-PRINCIPAL"
                luPrincipal = amount
            Case "LU-ADDSUM"
                addnPrincipal = amount
            Case "LU-JUDGE"
                legalPrincipal = amount
        End Select

    End Sub

    ''' <summary>
    ''' Deduct Sequence:
    ''' A for LU Principal
    ''' B for LU Interest
    ''' C for Addn Principal
    ''' D for Addn Interest
    ''' E for Legal Principal
    ''' F for Legal Interest
    ''' </summary>
    ''' <param name="amount"></param>
    ''' <param name="luPrincipal"></param>
    ''' <param name="luInterest"></param>
    ''' <param name="addnPrincipal"></param>
    ''' <param name="addnInterest"></param>
    ''' <param name="legalPrincipal"></param>
    ''' <param name="legalInterest"></param>
    Private Sub accrual_calculateDeduction(ByVal amount As Decimal,
                                           ByRef luPrincipal As Decimal, ByRef luInterest As Decimal,
                                           ByRef addnPrincipal As Decimal, ByRef addnInterest As Decimal,
                                           ByRef legalPrincipal As Decimal, ByRef legalInterest As Decimal)

        Dim deductVal As Decimal = 0

        For Each seq As Char In vppLUDeductSequence
            If amount <= 0 Then Exit For

            Select Case seq
                Case "A"
                    deductVal = accrual_getDeductAmount(amount, luPrincipal)
                    luPrincipal -= deductVal
                Case "B"
                    deductVal = accrual_getDeductAmount(amount, luInterest)
                    luInterest -= deductVal
                Case "C"
                    deductVal = accrual_getDeductAmount(amount, addnPrincipal)
                    addnPrincipal -= deductVal
                Case "D"
                    deductVal = accrual_getDeductAmount(amount, addnInterest)
                    addnInterest -= deductVal
                Case "E"
                    deductVal = accrual_getDeductAmount(amount, legalPrincipal)
                    legalPrincipal -= deductVal
                Case "F"
                    deductVal = accrual_getDeductAmount(amount, legalInterest)
                    legalInterest -= deductVal
            End Select
            amount -= deductVal
        Next

    End Sub

    Private Function accrual_getDeductAmount(ByVal amount As Decimal, ByVal deductObject As Decimal) As Decimal
        Return IIf(amount > deductObject, deductObject, amount)
    End Function

    Private Sub accrual_calculateTrans(ByVal code As Decimal, ByVal amount As Decimal, ByVal fromDate As Date, ByVal toDate As Date, ByVal subClass As String, ByVal isInvalid As Boolean,
                                       ByRef luPrincipalBal As Decimal, ByVal luInterestRate As Decimal, ByRef luInterestBal As Decimal,
                                       ByRef addnPrincipalBal As Decimal, ByVal addnInterestRate As Decimal, ByRef addnInterestBal As Decimal,
                                       ByRef legalPrincipalBal As Decimal, ByVal legalInterestRate As Decimal, ByRef legalInterestBal As Decimal)

        Dim luPrincipalOrig As Decimal = luPrincipalBal, addnPrincipalOrig As Decimal = addnPrincipalBal, legalPrincipalOrig As Decimal = legalPrincipalBal
        Dim luInterestOrig As Decimal = luInterestBal, addnInterestOrig As Decimal = addnInterestBal, legalInterestOrig As Decimal = legalInterestBal

        Dim luPrincipalIncurred As Decimal = 0, addnPrincipalIncurred As Decimal = 0, legalPrincipalIncurred As Decimal = 0
        Dim luInterestIncurred As Decimal = 0, addnInterestIncurred As Decimal = 0, legalInterestIncurred As Decimal = 0

        Call accrual_getARINPrincipalIncurred(subClass, amount, luPrincipalIncurred, addnPrincipalIncurred, legalPrincipalIncurred)
        Call accrual_getInterestIncurred(fromDate, toDate, luPrincipalBal, luInterestRate, luInterestIncurred, addnPrincipalBal, addnInterestRate, addnInterestIncurred, legalPrincipalBal, legalInterestRate, legalInterestIncurred)

        ' Should add to balance after Calculation of Interest
        luPrincipalBal += luPrincipalIncurred
        addnPrincipalBal += addnPrincipalIncurred
        legalPrincipalBal += legalPrincipalIncurred

        luInterestBal += luInterestIncurred
        addnInterestBal += addnInterestIncurred
        legalInterestBal += legalInterestIncurred

        Select Case subClass
            Case "RECEIPT"
                If Not isInvalid Then
                    Call accrual_calculateDeduction(amount, luPrincipalBal, luInterestBal, addnPrincipalBal, addnInterestBal, legalPrincipalBal, legalInterestBal)
                End If
            Case "FINALISE"
                luPrincipalBal = 0
                addnPrincipalBal = 0
                legalPrincipalBal = 0

                luInterestBal = 0
                addnInterestBal = 0
                legalInterestBal = 0
        End Select

        cls00Connection.UpdateDataZW("UPDATE [HPLUTR01] SET [LUSum]=" & luPrincipalBal - luPrincipalOrig & ", 
                                                            [LUSum_BAL]=" & luPrincipalBal & ", 
                                                            [LUSumIntIncurred]=" & luInterestIncurred & ", 
                                                            [LUSumInt_Bal]=" & luInterestBal & ", 
                                                            [LUSumIntPaid]=" & luInterestOrig + luInterestIncurred - luInterestBal & ", 
                                                            [LUAddSum]=" & addnPrincipalBal - addnPrincipalOrig & ", 
                                                            [LUAddSum_BAL]=" & addnPrincipalBal & ", 
                                                            [LUAddSumIntIncurred]=" & addnInterestIncurred & ", 
                                                            [LUAddSumInt_Bal]=" & addnInterestBal & ", 
                                                            [LUAddSumIntPaid]=" & addnInterestOrig + addnInterestIncurred - addnInterestBal & ", 
                                                            [LUJudgePrincipal]=" & legalPrincipalBal - legalPrincipalOrig & ", 
                                                            [LUJudgeBal]=" & legalPrincipalBal & ", 
                                                            [LUJudgeIntIncurred]=" & legalInterestIncurred & ", 
                                                            [LUJudgeInt_Bal]=" & legalInterestBal & ", 
                                                            [LUJudgeIntPaid]=" & legalInterestOrig + legalInterestIncurred - legalInterestBal & "
                                                            WHERE CODE=" & code)
    End Sub

    Public Sub Accrual_GetLUBalance(ByVal lu_ac As String, ByVal toDate As Date,
                                    ByVal docuID As String,
                                    ByRef luPrincipalBal As Decimal, ByRef addnPrincipalBal As Decimal, ByRef legalPrincipalBal As Decimal,
                                    ByRef luInterestBal As Decimal, ByRef addnInterestBal As Decimal, ByRef legalInterestBal As Decimal)

        Dim luIntRate As Decimal = 0, addnIntRate As Decimal = 0, legalIntRate As Decimal = 0
        Dim luInterest As Decimal = 0, addnInterest As Decimal = 0, legalInterest As Decimal = 0
        Dim luInterestIncurred As Decimal = 0, addnInterestIncurred As Decimal = 0, legalInterestIncurred As Decimal = 0
        Dim fromDate As Date = Date.MinValue

        Using dsLU As DataSet = cls00Connection.getDataSetZW("SELECT * FROM [HPLUMS01] WHERE LU_AC='" & cls00Regional.String_Filter(lu_ac) & "'")
            If RowCount(dsLU) > 0 Then
                luIntRate = Val(GetDsValue(dsLU, "LateRatePct")) / 100
                addnIntRate = Val(GetDsValue(dsLU, "LateRateAddnPct")) / 100
                legalIntRate = Val(GetDsValue(dsLU, "JudgementInt")) / 100

                fromDate = CDate(GetDsValue(dsLU, "FirstInstDt"))
            End If
        End Using

        Dim strSql As String = "SELECT TOP 1 * FROM [HPLUTR01] WHERE LU_AC='" & cls00Regional.String_Filter(lu_ac) & "' AND TrDate<=CONVERT(DATETIME, '" & toDate.ToString("dd/MM/yyyy") & "', 103) "

        If Not docuID.Equals(String.Empty) Then
            strSql = strSql & "AND DocuID<>'" & cls00Regional.String_Filter(docuID) & "' "
        End If

        strSql = strSql & "ORDER BY TrDate DESC, TransSeq DESC, Code DESC "

        Using dsLUTrans As DataSet = cls00Connection.getDataSetZW(strSql)
            If RowCount(dsLUTrans) > 0 Then
                luPrincipalBal = Val(GetDsValue(dsLUTrans, "LUSum_Bal"))
                addnPrincipalBal = Val(GetDsValue(dsLUTrans, "LUAddSum_Bal"))
                legalPrincipalBal = Val(GetDsValue(dsLUTrans, "LuJudgeBal"))

                luInterest = Val(GetDsValue(dsLUTrans, "LUSumInt_Bal"))
                addnInterest = Val(GetDsValue(dsLUTrans, "LUAddSumInt_Bal"))
                legalInterest = Val(GetDsValue(dsLUTrans, "LUJudgeInt_Bal"))

                fromDate = CDate(GetDsValue(dsLUTrans, "TrDate"))
            End If
        End Using

        Call accrual_getInterestIncurred(fromDate, toDate, luPrincipalBal, luIntRate, luInterestIncurred, addnPrincipalBal, addnIntRate, addnInterestIncurred, legalPrincipalBal, legalIntRate, legalInterestIncurred)

        luInterestBal = luInterest + luInterestIncurred
        addnInterestBal = addnInterest + addnInterestIncurred
        legalInterestBal = legalInterest + legalInterestIncurred
    End Sub

    Private Sub accrual_setLUMasterInfo(ByVal lu_ac As String)
        Dim addCost As Decimal = 0
        Dim lu_SumPD As Decimal = 0, addCostPD As Decimal = 0, judgementPrinPD As Decimal = 0
        Dim lu_Interest As Decimal = 0, addInterest As Decimal = 0, judgementInterest As Decimal = 0
        Dim lu_InterestPD As Decimal = 0, addInterestPD As Decimal = 0, judgementInterestPD As Decimal = 0
        Dim lastRecv_DT As String = " LastRecv_DT=Null"
        Dim lastTrDate As Date = Date.MinValue
        Dim finalizeStatus As String = "FinalizeStatus=FinalizeStatus"
        Dim lu_SumBal As Decimal = 0, addCostBal As Decimal = 0, judgementBal As Decimal = 0
        Dim transCount As Decimal = 0

        Using dsLU As DataSet = cls00Connection.getDataSetZW("SELECT * FROM HPLUMS01 WHERE LU_AC='" & cls00Regional.String_Filter(lu_ac) & "'")
            If RowCount(dsLU) > 0 Then

                Using dsTmp As DataSet = cls00Connection.getDataSetZW("SELECT SUM(LUSum) AS LUSum, SUM(LUSumIntIncurred) AS LUSumIntIncurred, SUM(LUSumIntPaid) AS LUSumIntPaid,
                                                               SUM(LUAddSum) AS LUAddSum, SUM(LUAddSumIntIncurred) AS LUAddSumIntIncurred, SUM(LUAddSumIntPaid) AS LUAddSumIntPaid, 
                                                               SUM(LUJudgePrincipal) AS LUJudgePrincipal, SUM(LUJudgeIntIncurred) AS LUJudgeIntIncurred, SUM(LUJudgeIntPaid) AS LUJudgeIntPaid, 
                                                               MAX(TrDate) AS LastTrDate, SubClass, COUNT(1) As TransCount
                                                               FROM [HPLUTR01] WHERE [LU_AC]='" & cls00Regional.String_Filter(lu_ac) & "' AND IsNull(IsInvalid, 0)=0
                                                               GROUP BY SubClass")
                    For i = 0 To RowCount(dsTmp) - 1
                        lu_Interest += Val(GetDsValue(dsTmp, "LUSumIntIncurred", i))
                        addInterest += Val(GetDsValue(dsTmp, "LUAddSumIntIncurred", i))
                        judgementInterest += Val(GetDsValue(dsTmp, "LUJudgeIntIncurred", i))

                        lu_SumBal += Val(GetDsValue(dsTmp, "LUSum", i))
                        addCostBal += Val(GetDsValue(dsTmp, "LUAddSum", i))
                        judgementBal += Val(GetDsValue(dsTmp, "LUJudgePrincipal", i))

                        Select Case GetDsValue(dsTmp, "SubClass", i)
                            Case "LU-ADDSUM"
                                addCost += Val(GetDsValue(dsTmp, "LUAddSum", i))
                                transCount += Val(GetDsValue(dsTmp, "TransCount", i))
                            Case "LU-PRINCIPAL", "LU-JUDGE"
                                transCount += Val(GetDsValue(dsTmp, "TransCount", i))
                            Case "RECEIPT"
                                lu_SumPD -= Val(GetDsValue(dsTmp, "LUSum", i))
                                addCostPD -= Val(GetDsValue(dsTmp, "LUAddSum", i))
                                judgementPrinPD -= Val(GetDsValue(dsTmp, "LUJudgePrincipal", i))

                                lu_InterestPD += Val(GetDsValue(dsTmp, "LUSumIntPaid", i))
                                addInterestPD += Val(GetDsValue(dsTmp, "LUAddSumIntPaid", i))
                                judgementInterestPD += Val(GetDsValue(dsTmp, "LUJudgeIntPaid", i))

                                If IsDate(GetDsValue(dsTmp, "LastTrDate", i)) Then
                                    lastRecv_DT = " LastRecv_DT=CONVERT(DATE, '" & CDate(GetDsValue(dsTmp, "LastTrDate", i)).ToString("dd/MM/yyyy") & "', 103)"
                                End If
                        End Select

                        If IsDate(GetDsValue(dsTmp, "LastTrDate", i)) AndAlso CDate(GetDsValue(dsTmp, "LastTrDate", i)) > lastTrDate Then
                            lastTrDate = CDate(GetDsValue(dsTmp, "LastTrDate", i))
                        End If
                    Next

                    If lu_SumBal <= 0 AndAlso addCostBal <= 0 AndAlso judgementBal <= 0 AndAlso GetDsValue(dsLU, "Status") = "P" AndAlso transCount > 0 Then
                        finalizeStatus = "FinalizeStatus='F', FDate=CONVERT(DATE, '" & lastTrDate.ToString("dd/MM/yyyy") & "', 103)"
                    Else
                        finalizeStatus = "FinalizeStatus='O', FDate=Null"
                    End If

                    cls00Connection.UpdateDataZW("UPDATE HPLUMS01 SET LU_SumPD=" & lu_SumPD & ", LU_Interest=" & lu_Interest & ", LU_InterestPD=" & lu_InterestPD & ", 
                                                              AddCost=" & addCost & ", AddCostPD=" & addCostPD & ", ADDInterest=" & addInterest & ", ADDInterestPD=" & addInterestPD & ", 
                                                              JudgementPrinPD=" & judgementPrinPD & ", JudgementInterest=" & judgementInterest & ", JudgementInterestPD=" & judgementInterestPD & ",
                                                              " & lastRecv_DT & ", " & finalizeStatus & "
                                                              WHERE [LU_AC]='" & cls00Regional.String_Filter(lu_ac) & "'")
                End Using
            End If
        End Using
    End Sub

#End Region

End Class
