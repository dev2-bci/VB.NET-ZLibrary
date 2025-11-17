Option Explicit On

Imports ZLibrary
Imports ZLibrary.mGlobal
Imports System.Data.SqlClient

Public Class z12Project

    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0
        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",projectcode) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & "'," & Left(New Random().Next, 15) & ")"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z00Common.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Public Function m12Project_WIPType(ByVal vCostType As String, ByVal vSubCat As String) As String
        m12Project_WIPType = ""

        Dim vWIP As String
        vWIP = ""

        If vSubCat = "COG" Then
            Select Case vCostType
                Case "MAT"
                    vWIP = "CogMaterial"
                Case "MC"
                    vWIP = "CogMachinery"
                Case "SC"
                    vWIP = "CogSubCon"
                Case "LB"
                    vWIP = "CogLabour"
                Case "OT"
                    vWIP = "CogOthers"
            End Select
        Else
            Select Case vCostType
                Case "MAT"
                    vWIP = "WipMaterial"
                Case "MC"
                    vWIP = "WipMachinery"
                Case "SC"
                    vWIP = "WipSubCon"
                Case "LB"
                    vWIP = "WipLabour"
                Case "OT"
                    vWIP = "WipOthers"
            End Select
        End If

        m12Project_WIPType = vWIP
    End Function

    Public Sub m12Project_UpdateWIP(ByVal vProjectCode As String, ByVal vPeriod As String, ByVal vWIPType As String, ByVal vAmount As Double)
        Dim vRsStr As String

        ' Base Amount
        vRsStr = "UPDATE m12Project SET " & _
                vWIPType & Right(vPeriod, 2) & " = " & vWIPType & Right(vPeriod, 2) & " + " & vAmount & _
                " WHERE ProjectCode = '" & vProjectCode & "' "

        If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then
            Throw New Exception("Error occurred in m12Project_UpdateWIP ")
        End If

        Call m12Project_WIP_Process(vPeriod)
    End Sub

    Public Sub m12Project_WIP_Process(ByVal vPeriod As String)
        Dim LSstr As String, LSsql As String
        Dim LImax As Integer
        LImax = Val(Right(vPeriod, 2))

        Dim LIwip As Integer, LIperiod As Integer
        Dim LSwip() As String

        LSstr = "WipMaterial,WipMachinery,WipSubcon,WipLabour,WipOthers,BilledAmount," & _
                "CogMaterial,CogMachinery,CogSubcon,CogLabour,CogOthers"

        LSwip = Split(LSstr, ",")

        For LIwip = 0 To 10
            LSsql = "UPDATE m12Project SET " & Replace(LSwip(LIwip), "Cog", "Cogs") & " = "
            For LIperiod = 0 To LImax
                If LIperiod = LImax Then
                    LSsql = LSsql & LSwip(LIwip) & Format(LIperiod, "00")
                Else
                    LSsql = LSsql & LSwip(LIwip) & Format(LIperiod, "00") & " + "
                End If
            Next LIperiod

            If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then
                Throw New Exception("Error occurred in m12Project_WIP_Process ")
            End If
        Next LIwip
    End Sub

    Public Sub m12SubContract_Recal_PoPaid(Optional ByVal vPayableVoucher As String = "", Optional ByVal vSubContractID As String = "")
        Try
            Dim LSsql As String
            ' Get the Po Paid by ratio of the total amount * total paid / total payable
            ' From payable detail table
            LSsql = "UPDATE m12SubContract SET PoPaid = (SELECT SUM(D.ValueOriginal*(C.DebitOriginal+C.PaymentOriginal)/(C.ValueOriginal+C.GstOriginal) ) " & _
                "FROM m02Po A, m02PoDet B, m02Payable C, m02PayableDet D, m12SubContract E " & _
                "WHERE A.PoNumber = B.PoNumber AND C.VoucherNumber = D.VoucherNumber " & _
                "AND B.PoNumber   = D.PoNumber AND B.Code = D.PoCode " & _
                "AND A.PostStatus = 'P'        AND C.PostStatus = 'P' AND B.SubCode='PROJ' AND ltrim(rtrim(B.SubType))='SC' " & _
                "AND B.RefType    = m12SubContract.ProjectCode        AND B.SubContractID = E.SubContractID "
            If vPayableVoucher <> "" Then LSsql = LSsql & "AND C.VoucherNumber = '" & cls00Regional.String_Filter(vPayableVoucher) & "' "
            If vSubContractID <> "" Then LSsql = LSsql & "AND E.SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            LSsql = LSsql & ") "
            If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("update m12SubContract error")

            ' Set NULL Po Paid Value to 0
            LSsql = "UPDATE m12SubContract SET PoPaid = 0 " & _
                "FROM m02PayableDet A, m12SubContract B WHERE A.SubContractID = B.SubContractID AND B.PoPaid IS NULL "
            If vPayableVoucher <> "" Then LSsql = LSsql & "AND A.VoucherNumber = '" & cls00Regional.String_Filter(vPayableVoucher) & "' "
            If vSubContractID <> "" Then LSsql = LSsql & "AND B.SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("update m12SubContract error")

            ' Recal Po Bal Value
            LSsql = "UPDATE m12SubContract SET PoBal = PoVal - PoPaid " & _
                "FROM m02PayableDet A, m12SubContract B WHERE A.SubContractID = B.SubContractID "
            If vPayableVoucher <> "" Then LSsql = LSsql & "AND A.VoucherNumber = '" & cls00Regional.String_Filter(vPayableVoucher) & "' "
            If vSubContractID <> "" Then LSsql = LSsql & "AND B.SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            If cls00Connection.UpdateData(LSsql, vpConnStr) = False Then MsgBox("update m12SubContract error")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Sub m12Project_WIP_Clear(ByVal vPeriodFrom As String, ByVal vPeriodTo As String)
        Try
            Dim LSstr As String, LSsql As String
            Dim LIfrom As Integer, LIto As Integer
            Dim i As Integer

            LIfrom = Val(Right(vPeriodFrom, 2))
            LIto = Val(Right(vPeriodTo, 2))
            'The projects now don't support more than 13 periods
            'If LIto > 13 Then LIto = 13

            'If the Period is EMPTY, that means clear ALL
            If LIfrom = 0 Then LIfrom = 1
            If LIto = 0 Then LIto = 12

            Dim LIwip As Integer ', LIperiod As Integer
            Dim LSwip() As String

            LSstr = "WipMaterial,WipMachinery,WipSubcon,WipLabour,WipOthers,BilledAmount," & _
                    "CogMaterial,CogMachinery,CogSubcon,CogLabour,CogOthers"

            LSwip = Split(LSstr, ",")

            For LIwip = 0 To 10
                LSsql = "UPDATE m12Project SET " & LSwip(LIwip)

                For i = LIfrom To LIto
                    cls00Connection.UpdateData(LSsql & Format(i, "00") & " = 0", vpConnStr)
                Next i
            Next LIwip
        Catch ex As Exception
            MsgBox("<z12Project.m12Project_WIP_Clear> " & Err.Description)
        End Try
    End Sub

    Public Sub Project_Recalculate(ByVal vProject As String, Optional ByVal vCostCode As String = "", _
                                        Optional ByVal vMaterialCode As String = "")
        Try
            Dim vTable As String
            Dim vSql As String
            Dim vCostType() As String
            Dim vModuleX() As String
            Dim vTable1() As String, vTable2() As String, vTable3() As String
            Dim i As Integer
            Dim j As Integer
            Dim vTemp As New DataSet
            Dim vTempVal As Double
            Dim vSel_Modu As String

            vCostType = Split("'MAT','MC','SC','LB','OT'", ",")
            '~Include ARIN into vModuleX array
            vModuleX = Split("'PURO','APIN','APPO','PAYV','OTHR','JRNV','ARIN'", ",")

            If vCostCode = "" And vMaterialCode = "" Then ' m12Project
                vTable = "m12Project"
                'vTable1 - Stores those PROJECTED fields in Db Table
                vTable1 = Split("AmountMaterial,AmountMachinery,AmountSubCon,AmountLabour,OtherAmount", ",")
                'Stores those ACTUAL fields in Db Table
                vTable3 = Split("ActualAmtMaterial,ActualAmtMachinery,ActualAmtSubCon,ActualAmtLabour,ActualAmtOther", ",")
                '~Include AmountSales into vTable2 array
                'vTable2 - Stores those ACCT fields (PO, AP, APPO, PAYV, JRNV, SLS, OTH) in Db Table
                vTable2 = Split("AmountPo,AmountAp,AmountPoAp,AmountPayv,AmountOther,AmountJrnv," & _
                                "AmountSales", ",")   ' --/

                For i = 0 To 4 'PROJECTED COST -> without APPO
                    vTemp = cls00Connection.getDataSet("SELECT SUM(BaseAmt) as V FROM m12ProjectTransaction WHERE COSTTYPE = " & vCostType(i) & _
                        " AND m12ProjectTransaction.ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' AND MODULEX <> 'APPO'")
                    If RowCount(vTemp) <= 0 Then
                        vTempVal = 0
                    Else
                        vTempVal = Val(GetDsValue(vTemp, "v"))
                    End If

                    vTemp.Clear()

                    vSql = "UPDATE m12Project SET " & vTable1(i) & " = " & vTempVal & _
                        " WHERE m12Project.ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"

                    cls00Connection.UpdateData(vSql)
                Next i

                vTempVal = 0
                For i = 0 To 4 ' Calculate ACTUAL COST -> without PURO
                    vTemp = cls00Connection.getDataSet("SELECT SUM(BaseAmt) as V FROM m12ProjectTransaction WHERE " _
                        & "CostType = " & vCostType(i) & "AND ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' " _
                        & "AND ModuleX <> 'PURO' ")
                    If RowCount(vTemp) <= 0 Then
                        vTempVal = 0
                    Else
                        vTempVal = Val(GetDsValue(vTemp, "v"))
                    End If

                    vTemp.Clear()

                    vSql = "UPDATE m12Project SET " & vTable3(i) & " = " & vTempVal _
                         & "WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                    cls00Connection.UpdateData(vSql)
                Next i

                For j = 0 To 6
                    vSel_Modu = " MODULEX = " & vModuleX(j)
                    'DICS - 21 Jun 2005, also go to AmountOther
                    If vTable2(j) = "AmountOther" Then vSel_Modu = " (MODULEX=" & vModuleX(j) & " OR MODULEX='DICS') "

                    vSql = "UPDATE m12Project SET " & vTable2(j) & " = " & _
                        "(SELECT SUM(BaseAmt) FROM m12ProjectTransaction WHERE " & vSel_Modu & _
                        " AND ProjectCode = m12Project.ProjectCode) " & _
                        " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"

                    cls00Connection.UpdateData(vSql)

                    vSql = "UPDATE m12Project SET " & vTable2(j) & " = 0 " & _
                        " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'" & _
                        " AND " & vTable2(j) & " IS NULL"

                    cls00Connection.UpdateData(vSql)
                Next j

                ' SUMMARY 1+2+4+5+6
                vSql = "UPDATE m12Project SET AmountTotal = " & _
                        " AmountPo+AmountAp+AmountPayv+AmountOther+AmountJrnv+AmountSales" & _
                        " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                cls00Connection.UpdateData(vSql)

                Call Project_Recalc_ClientBilling(vProject)

                Dim decVOContractValue As Decimal = Val(cls12Project.m12VariationOrder_CalVOContractValue(vProject))
                Dim decOrgContractValue As Decimal = 0
                vTemp = cls00Connection.getDataSet("SELECT OrgContractValue FROM m12Project WHERE ProjectCode = '" & vProject & "'")
                If RowCount(vTemp) > 0 Then decOrgContractValue = Val(GetDsValue(vTemp, "OrgContractValue"))
                Dim strSql As String = "UPDATE m12Project SET VOContractValue = '" & Val(cls12Project.m12VariationOrder_CalVOContractValue(vProject)) & "', ValueContractOriginal = '" & (decOrgContractValue + decVOContractValue) & "' WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                cls00Connection.UpdateData(strSql)


                ' BilledAmountRetention
                Dim LNbillRetention As Double
                LNbillRetention = 0
                vTemp = cls00Connection.getDataSet("SELECT SUM(-m02SalesDet.ValueBase) as A From m02Sales,m02SalesDet WHERE " & _
                        " m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P' " & _
                        " AND m02SalesDet.SubCode = 'PROJ' AND m02SalesDet.RefType = '" & cls00Regional.String_Filter(vProject) & "' " & _
                        " AND m02SalesDet.ClaimReten = 'R' ")
                If RowCount(vTemp) > 0 Then LNbillRetention = LNbillRetention + Val(GetDsValue(vTemp, "a"))

                vSql = "UPDATE m12Project SET BilledAmountRetention = " & LNbillRetention & _
                      " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                cls00Connection.UpdateData(vSql)

                ' BilledReceived
                Dim LNdirectRecv As Double
                Dim LNORGContractRecv As Double, LNVoRecv As Double
                LNdirectRecv = 0
                LNORGContractRecv = 0
                LNVoRecv = 0
                vTemp = cls00Connection.getDataSet("SELECT SUM(m02SalesDet.ValueBase * (m02Sales.ReceiptBase + m02Sales.CreditBase) / (m02Sales.ValueBase + m02Sales.GstBase)) as A " & _
                       " From m02Sales,m02SalesDet WHERE " & _
                       " m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P' " & _
                       " AND m02Sales.ValueBase + m02Sales.GstBase <> 0 " & _
                       " AND m02SalesDet.SubCode = 'PROJ' AND m02SalesDet.RefType = '" & cls00Regional.String_Filter(vProject) & "'" & _
                       " AND (m02SalesDet.VONumber = '' OR m02SalesDet.VONumber IS NULL)")
                If RowCount(vTemp) > 0 Then LNORGContractRecv = LNORGContractRecv + Val(GetDsValue(vTemp, "a"))

                vTemp = cls00Connection.getDataSet("SELECT SUM(m12DirectRecvDet.ValueBase) as A From m12DirectRecv,m12DirectRecvDet WHERE " & _
                        " m12DirectRecv.DocID = m12DirectRecvDet.DocID AND m12DirectRecv.Status = 'P' " & _
                        " AND m12DirectRecvDet.RefType = '" & cls00Regional.String_Filter(vProject) & "'")
                If RowCount(vTemp) > 0 Then LNORGContractRecv = LNORGContractRecv + Val(GetDsValue(vTemp, "a"))

                vSql = "UPDATE m12Project SET ORGContractRecv = " & LNORGContractRecv & _
                      " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                cls00Connection.UpdateData(vSql) '[ORG Receipt /]


                vTemp = cls00Connection.getDataSet("SELECT SUM(m02SalesDet.ValueBase * (m02Sales.ReceiptBase + m02Sales.CreditBase) / (m02Sales.ValueBase + m02Sales.GstBase)) as A " & _
                        " From m02Sales,m02SalesDet WHERE " & _
                        " m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P' " & _
                        " AND m02Sales.ValueBase + m02Sales.GstBase <> 0 " & _
                        " AND m02SalesDet.SubCode = 'PROJ' AND m02SalesDet.RefType = '" & cls00Regional.String_Filter(vProject) & "'" & _
                        " AND (m02SalesDet.VONumber <> '' AND m02SalesDet.VONumber IS NOT NULL)")
                If RowCount(vTemp) > 0 Then LNVoRecv = LNVoRecv + Val(GetDsValue(vTemp, "a"))

                vSql = "UPDATE m12Project SET VOContractRecv = " & LNVoRecv & _
                      " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                cls00Connection.UpdateData(vSql) '[VO Receipt /]

                ' Received amount by ratio
                vTemp = cls00Connection.getDataSet("SELECT SUM(m02SalesDet.ValueBase * (m02Sales.ReceiptBase + m02Sales.CreditBase) / (m02Sales.ValueBase + m02Sales.GstBase)) as A " & _
                        " From m02Sales,m02SalesDet WHERE " & _
                        " m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P' " & _
                        " AND m02Sales.ValueBase + m02Sales.GstBase <> 0 " & _
                        " AND m02SalesDet.SubCode = 'PROJ' AND m02SalesDet.RefType = '" & cls00Regional.String_Filter(vProject) & "'")
                If RowCount(vTemp) > 0 Then LNdirectRecv = LNdirectRecv + Val(GetDsValue(vTemp, "a"))

                vTemp = cls00Connection.getDataSet("SELECT SUM(m12DirectRecvDet.ValueBase) as A From m12DirectRecv,m12DirectRecvDet WHERE " & _
                        " m12DirectRecv.DocID = m12DirectRecvDet.DocID AND m12DirectRecv.Status = 'P' " & _
                        " AND m12DirectRecvDet.RefType = '" & cls00Regional.String_Filter(vProject) & "'")
                If RowCount(vTemp) > 0 Then LNdirectRecv = LNdirectRecv + Val(GetDsValue(vTemp, "a"))

                vSql = "UPDATE m12Project SET DirectReceipt = " & LNdirectRecv & _
                      " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                cls00Connection.UpdateData(vSql)

                ' Budget Total
                Call Project_Recalc_Budget(vProject)

                vTemp.Clear()

            ElseIf vCostCode = "1" Then 'm12ProjectCostDet
                vTable = "m12ProjectCostDet"

                vTable1 = Split("MATERIAL,MACHINERY,SUBCON,LABOUR,OTHERS", ",")
                vTable2 = Split("PO,AP,POAP,PAYV,OTHERS,JRNV", ",")
                'Stores fields in Db Table for Calculation of Actual Cost
                vTable3 = Split("ActualMAT, ActualMC, ActualSC, ActualLB, ActualOTH", ",")

                For i = 0 To 4
                    For j = 0 To 5
                        vSel_Modu = " MODULEX = " & vModuleX(j)
                        'DICS - 12 Dec 2006, also go to OTHERS
                        If vTable2(j) = "OTHERS" Then vSel_Modu = " (MODULEX=" & vModuleX(j) & " OR MODULEX='DICS') "

                        vSql = "UPDATE m12ProjectCostDet SET " & vTable1(i) & vTable2(j) & " = " & _
                            "(SELECT SUM(BaseAmt) FROM m12ProjectTransaction WHERE COSTTYPE = " & vCostType(i) & _
                            " AND " & vSel_Modu & _
                            " AND ProjectCode = m12ProjectCostDet.ProjectCode  " & _
                            " AND CostCode = m12ProjectCostDet.DetailCode) " & _
                            " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                        cls00Connection.UpdateData(vSql)

                        vSql = "UPDATE m12ProjectCostDet SET " & vTable1(i) & vTable2(j) & " = 0 " & _
                            " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' " & _
                            " AND " & vTable1(i) & vTable2(j) & " IS NULL"

                        cls00Connection.UpdateData(vSql)
                    Next j

                    'SUMMARY 1+2+4+5+6   PROJECTED COST -- without APPO
                    vSql = "UPDATE m12ProjectCostDet SET " & vTable1(i) & "SUMMARY = " & _
                            vTable1(i) & "PO+" & vTable1(i) & "AP+" & _
                            vTable1(i) & "PAYV+" & vTable1(i) & "OTHERS+" & vTable1(i) & "JRNV " & _
                            " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                    cls00Connection.UpdateData(vSql)

                    ' Calculate Actual Cost for each fields
                    'SUMMARY 2+3+4+5+6    ACTUAL COST -- without PO
                    vSql = "UPDATE m12ProjectCostDet SET " & vTable3(i) & "SUMMARY = " _
                         & vTable1(i) & "AP + " & vTable1(i) & "POAP + " & vTable1(i) & "PAYV + " _
                         & vTable1(i) & "OTHERS + " & vTable1(i) & "JRNV " _
                         & "WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                    cls00Connection.UpdateData(vSql)
                Next i

                'Cost To Date      PROJECTED COST
                vSql = "UPDATE m12ProjectCostDet SET CostToDate=MaterialSummary+MachinerySummary+SubConSummary+" & _
                        "LabourSummary+OthersSummary WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                cls00Connection.UpdateData(vSql)

                'Calculate Actual Cost To Date for that particular Project
                'Actual Cost To Date      ACTUAL COST
                vSql = "UPDATE m12ProjectCostDet SET ActualCostToDate = ActualMatSummary + ActualMcSummary + " _
                     & "ActualScSummary + ActualLbSummary + ActualOthSummary WHERE ProjectCode = '" _
                     & cls00Regional.String_Filter(vProject) & "' "
                cls00Connection.UpdateData(vSql)

                'AmountPO..AP..POAP..PAYV..JRNV..OTHERS..TOTAL
                For j = 0 To 5
                    vSql = "UPDATE m12ProjectCostDet Set Amount" & vTable2(j) & "=Material" & vTable2(j) & "+" & _
                        "Machinery" & vTable2(j) & "+SubCon" & vTable2(j) & "+Labour" & vTable2(j) & "+Others" & _
                        vTable2(j) & " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                    cls00Connection.UpdateData(vSql)
                Next j
                vSql = "UPDATE m12ProjectCostDet Set AmountTotal=MaterialSummary+" & _
                        "MachinerySummary+SubConSummary+LabourSummary+OthersSummary " & _
                        "WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                cls00Connection.UpdateData(vSql)

            ElseIf vMaterialCode = "1" Then 'm12ProjectMaterial

                vTable = "m12ProjectMaterial"

                vTable1 = Split("QtyPo,QtyAp,QtyPoAp,QtyPayv,QtyOthers,QtyJrnv", ",")
                vTable2 = Split("AmtPo,AmtAp,AmtPoAp,AmtPayv,AmtOthers,AmtJrnv", ",")

                For j = 0 To 5
                    vSel_Modu = " MODULEX = " & vModuleX(j)
                    'DICS - 12 Dec 2006, also go to QtyOthers
                    If vTable1(j) = "QtyOthers" Then vSel_Modu = " (MODULEX=" & vModuleX(j) & " OR MODULEX='DICS') "

                    vSql = "UPDATE m12ProjectMaterial SET " & vTable1(j) & " = " & _
                        "(SELECT SUM(QUANTITY) FROM m12ProjectTransaction WHERE " & vSel_Modu & _
                        " AND ProjectCode = m12ProjectMaterial.ProjectCode " & _
                        " AND MaterialCode = m12ProjectMaterial.MaterialCode) " & _
                        " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                    cls00Connection.UpdateData(vSql)

                    vSql = "UPDATE m12ProjectMaterial SET " & vTable1(j) & " = 0 " & _
                        " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' AND " & _
                        vTable1(j) & " IS NULL"
                    cls00Connection.UpdateData(vSql)


                    vSel_Modu = " MODULEX = " & vModuleX(j)
                    'DICS - 12 Dec 2006, also go to AmtOthers
                    If vTable2(j) = "AmtOthers" Then vSel_Modu = " (MODULEX=" & vModuleX(j) & " OR MODULEX='DICS') "

                    vSql = "UPDATE m12ProjectMaterial SET " & vTable2(j) & " = " & _
                        "(SELECT SUM(BaseAmt) FROM m12ProjectTransaction WHERE " & vSel_Modu & _
                        " AND ProjectCode = m12ProjectMaterial.ProjectCode " & _
                        " AND MaterialCode = m12ProjectMaterial.MaterialCode) " & _
                        " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                    cls00Connection.UpdateData(vSql)

                    vSql = "UPDATE m12ProjectMaterial SET " & vTable2(j) & " = 0 " & _
                        " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' AND " & _
                        vTable2(j) & " IS NULL"
                    cls00Connection.UpdateData(vSql)
                Next j

                vSql = "UPDATE m12ProjectMaterial SET QtyTotal = " & _
                    " QtyPo+QtyAp+QtyPayv+QtyOthers+QtyJrnv " & _
                    " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                cls00Connection.UpdateData(vSql)


                vSql = "UPDATE m12ProjectMaterial SET AmtTotal = " & _
                    " AmtPo+AmtAp+AmtPayv+AmtOthers+AmtJrnv " & _
                    " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'"
                cls00Connection.UpdateData(vSql)

                'Calculate ACTUAL COST & QTY
                'Total   ACTUAL COST -- without PO  2+3+4+5+6
                vSql = "UPDATE m12ProjectMaterial SET ActualQtyTtl = " _
                     & "QtyAp + QtyPoAp + QtyPayv + QtyOthers + QtyJrnv " _
                     & "WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                cls00Connection.UpdateData(vSql)

                vSql = "UPDATE m12ProjectMaterial SET ActualAmtTtl = " _
                     & "AmtAp + AmtPoAp + AmtPayv + AmtOthers + AmtJrnv " _
                     & "WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                cls00Connection.UpdateData(vSql)
            Else 'm12ProjectCostDetMaterial

                vTable = "m12ProjectCostDetMaterial"

                vTable1 = Split("QtyPo,QtyAp,QtyPoAp,QtyPayv,QtyOthers,QtyJrnv", ",")
                vTable2 = Split("AmtPo,AmtAp,AmtPoAp,AmtPayv,AmtOthers,AmtJrnv", ",")

                For j = 0 To 5
                    vSel_Modu = " MODULEX = " & vModuleX(j)
                    'DICS - 12 Dec 2006, also go to QtyOthers
                    If vTable1(j) = "QtyOthers" Then vSel_Modu = " (MODULEX=" & vModuleX(j) & " OR MODULEX='DICS') "

                    vSql = "UPDATE m12ProjectCostDetMaterial SET " & vTable1(j) & " = " & _
                        "(SELECT SUM(QUANTITY) FROM m12ProjectTransaction WHERE " & vSel_Modu & _
                        " AND m12ProjectCostDetMaterial.ProjectCode = m12ProjectTransaction.ProjectCode " & _
                        " AND m12ProjectCostDetMaterial.DetailCode = m12ProjectTransaction.CostCode " & _
                        " AND m12ProjectCostDetMaterial.MaterialCode = m12ProjectTransaction.MaterialCode) " & _
                        " FROM m12ProjectCostDetMaterial,m12ProjectTransaction " & _
                        " WHERE m12ProjectCostDetMaterial.ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'" & _
                        " AND m12ProjectCostDetMaterial.DetailCode = '" & cls00Regional.String_Filter(vCostCode) & "'"
                    cls00Connection.UpdateData(vSql)

                    vSql = "UPDATE m12ProjectCostDetMaterial SET " & vTable1(j) & " = 0 " & _
                        " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' AND " & _
                        vTable1(j) & " IS NULL " & _
                        " AND m12ProjectCostDetMaterial.DetailCode = '" & cls00Regional.String_Filter(vCostCode) & "'"
                    cls00Connection.UpdateData(vSql)


                    vSel_Modu = " MODULEX = " & vModuleX(j)
                    'DICS - 12 Dec 2006, also go to AmtOthers
                    If vTable2(j) = "AmtOthers" Then vSel_Modu = " (MODULEX=" & vModuleX(j) & " OR MODULEX='DICS') "

                    vSql = "UPDATE m12ProjectCostDetMaterial SET " & vTable2(j) & " = " & _
                        "(SELECT SUM(BaseAmt) FROM m12ProjectTransaction WHERE " & vSel_Modu & _
                        " AND m12ProjectCostDetMaterial.ProjectCode = m12ProjectTransaction.ProjectCode " & _
                        " AND m12ProjectCostDetMaterial.DetailCode = m12ProjectTransaction.CostCode " & _
                        " AND m12ProjectCostDetMaterial.MaterialCode = m12ProjectTransaction.MaterialCode) " & _
                        " FROM m12ProjectCostDetMaterial,m12ProjectTransaction " & _
                        " WHERE m12ProjectCostDetMaterial.ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'" & _
                        " AND m12ProjectCostDetMaterial.DetailCode = '" & cls00Regional.String_Filter(vCostCode) & "'"
                    cls00Connection.UpdateData(vSql)

                    vSql = "UPDATE m12ProjectCostDetMaterial SET " & vTable2(j) & " = 0 " & _
                        " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' AND " & _
                        vTable2(j) & " IS NULL " & _
                        " AND m12ProjectCostDetMaterial.DetailCode = '" & cls00Regional.String_Filter(vCostCode) & "'"

                    cls00Connection.UpdateData(vSql)
                Next j

                vSql = "UPDATE m12ProjectCostDetMaterial SET QtyTotal = " & _
                    " QtyPo+QtyAp+QtyPayv+QtyOthers+QtyJrnv " & _
                    " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'" & _
                    " AND DetailCode = '" & cls00Regional.String_Filter(vCostCode) & "'"
                cls00Connection.UpdateData(vSql)


                vSql = "UPDATE m12ProjectCostDetMaterial SET AmtTotal = " & _
                    " AmtPo+AmtAp+AmtPayv+AmtOthers+AmtJrnv " & _
                    " WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'" & _
                    " AND DetailCode = '" & cls00Regional.String_Filter(vCostCode) & "'"
                cls00Connection.UpdateData(vSql)

                ' Calculate Actual Qty & Amt
                'Total   ACTUAL COST -- without PO   2+3+4+5+6
                vSql = "UPDATE m12ProjectCostDetMaterial SET ActualQtyTtl = " _
                     & "QtyAp + QtyPoAp + QtyPayv + QtyOthers + QtyJrnv " _
                     & "WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' " _
                     & "AND DetailCode = '" & cls00Regional.String_Filter(vCostCode) & "' "
                cls00Connection.UpdateData(vSql)

                vSql = "UPDATE m12ProjectCostDetMaterial SET ActualAmtTtl = " _
                     & "AmtAp + AmtPoAp + AmtPayv + AmtOthers + AmtJrnv " _
                     & "WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' " _
                     & "AND DetailCode = '" & cls00Regional.String_Filter(vCostCode) & "' "
                cls00Connection.UpdateData(vSql)
            End If
        Catch ex As Exception
            MsgBox("<z12Project.Project_Recalculate> " & Err.Description)
        End Try
    End Sub

    Public Sub Project_Recalc_ClientBilling(ByVal pStrProjectCode As String)
        ' To Calculate Org Contract value from SlsInv + DirectBill, VO Contract, Total Contract value
        Try
            Dim dblOrgBillAmt As Double = 0, dblVOBillAmt As Double = 0, dblTtlBillAmt As Double = 0
            Dim strSql As String = ""
            Dim dsTemp As DataSet = Nothing

            ' Calculate Org Contract value from SlsInv + DirectBill
            strSql = "SELECT SUM(B.ValueBase) as BillAmt FROM m02Sales A, m02SalesDet B WHERE " & _
                    "A.VoucherNumber = B.VoucherNumber AND A.PostStatus = 'P' AND B.SubCode = 'PROJ' " & _
                    "AND B.RefType = '" & cls00Regional.String_Filter(pStrProjectCode) & "' AND AutoPost = 0 " & _
                    "AND (B.VONumber = '' OR B.VONumber IS NULL) "
            dsTemp = cls00Connection.getDataSet(strSql)

            If RowCount(dsTemp) > 0 Then dblOrgBillAmt = dblOrgBillAmt + Val(GetDsValue(dsTemp, "BillAmt"))
            dsTemp.Clear()

            dsTemp = cls00Connection.getDataSet("SELECT SUM(m12DirectBillDet.ValueBase) as A From m12DirectBill,m12DirectBillDet WHERE " & _
                    " m12DirectBill.DocID = m12DirectBillDet.DocID AND m12DirectBill.Status = 'P' " & _
                    " AND m12DirectBillDet.RefType = '" & cls00Regional.String_Filter(pStrProjectCode) & "'")
            If RowCount(dsTemp) > 0 Then dblOrgBillAmt = dblOrgBillAmt + Val(GetDsValue(dsTemp, "a"))

            strSql = "UPDATE m12Project SET OrgContractBillings = " & dblOrgBillAmt & _
                  " WHERE ProjectCode = '" & cls00Regional.String_Filter(pStrProjectCode) & "' "
            cls00Connection.UpdateData(strSql)

            ' Calculate VO Contract value from SlsInv
            strSql = "SELECT SUM(B.ValueBase) as BillAmt FROM m02Sales A, m02SalesDet B WHERE " & _
                    "A.VoucherNumber = B.VoucherNumber AND A.PostStatus = 'P' AND B.SubCode = 'PROJ' " & _
                    "AND B.RefType = '" & cls00Regional.String_Filter(pStrProjectCode) & "' AND AutoPost = 0 " & _
                    "AND (VONumber <> '' AND VONumber IS NOT NULL) "
            dsTemp = cls00Connection.getDataSet(strSql)

            If RowCount(dsTemp) > 0 Then dblVOBillAmt = dblVOBillAmt + Val(GetDsValue(dsTemp, "BillAmt"))

            strSql = "UPDATE m12Project SET VOContractBillings = " & dblVOBillAmt & _
                  " WHERE ProjectCode = '" & cls00Regional.String_Filter(pStrProjectCode) & "' "
            cls00Connection.UpdateData(strSql)

            ' Calculate Total Billing Amt
            dblTtlBillAmt = dblOrgBillAmt + dblVOBillAmt

            strSql = "UPDATE m12Project SET BilledAmountClient = " & dblTtlBillAmt & _
                    " WHERE ProjectCode = '" & cls00Regional.String_Filter(pStrProjectCode) & "' "
            cls00Connection.UpdateData(strSql)

            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.Project_Recalc_ClientBilling> " & Err.Description)
        End Try
    End Sub

    Public Sub Project_Recalc_Received(ByVal pStrProjectCode As String)
        Try
            Dim dblDirectRecv As Double = 0, dblOrgContractRecv As Double = 0, dblVORecv As Double = 0, _
                dblTotalRecv As Double = 0
            Dim dsTemp As DataSet = Nothing, strSql As String = ""

            ' Calculate Org Contract Received amt from SlsInv for those alrady Paid
            dsTemp = cls00Connection.getDataSet("SELECT SUM(m02SalesDet.ValueBase * (m02Sales.ReceiptBase + m02Sales.CreditBase) / (m02Sales.ValueBase + m02Sales.GstBase)) as A " & _
                   " From m02Sales,m02SalesDet WHERE " & _
                   " m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P' " & _
                   " AND m02Sales.ValueBase + m02Sales.GstBase <> 0 " & _
                   " AND m02SalesDet.SubCode = 'PROJ' AND m02SalesDet.RefType = '" & cls00Regional.String_Filter(pStrProjectCode) & "'" & _
                   " AND (m02SalesDet.VONumber = '' OR m02SalesDet.VONumber IS NULL)")
            If RowCount(dsTemp) > 0 Then dblOrgContractRecv = dblOrgContractRecv + Val(GetDsValue(dsTemp, "a"))

            dsTemp = cls00Connection.getDataSet("SELECT SUM(m12DirectRecvDet.ValueBase) as A From m12DirectRecv,m12DirectRecvDet WHERE " & _
                    " m12DirectRecv.DocID = m12DirectRecvDet.DocID AND m12DirectRecv.Status = 'P' " & _
                    " AND m12DirectRecvDet.RefType = '" & cls00Regional.String_Filter(pStrProjectCode) & "'")
            If RowCount(dsTemp) > 0 Then dblOrgContractRecv = dblOrgContractRecv + Val(GetDsValue(dsTemp, "a"))

            strSql = "UPDATE m12Project SET OrgContractRecv = " & dblOrgContractRecv & _
                  " WHERE ProjectCode = '" & cls00Regional.String_Filter(pStrProjectCode) & "' "
            cls00Connection.UpdateData(strSql)

            ' Calculate VO Contract Received amt from SlsInv for those already Paid
            dsTemp = cls00Connection.getDataSet("SELECT SUM(m02SalesDet.ValueBase * (m02Sales.ReceiptBase + m02Sales.CreditBase) / (m02Sales.ValueBase + m02Sales.GstBase)) as A " & _
                    " From m02Sales,m02SalesDet WHERE " & _
                    " m02Sales.VoucherNumber = m02SalesDet.VoucherNumber AND m02Sales.PostStatus = 'P' " & _
                    " AND m02Sales.ValueBase + m02Sales.GstBase <> 0 " & _
                    " AND m02SalesDet.SubCode = 'PROJ' AND m02SalesDet.RefType = '" & cls00Regional.String_Filter(pStrProjectCode) & "'" & _
                    " AND (m02SalesDet.VONumber <> '' AND m02SalesDet.VONumber IS NOT NULL)")
            If RowCount(dsTemp) > 0 Then dblVORecv = dblVORecv + Val(GetDsValue(dsTemp, "a"))

            strSql = "UPDATE m12Project SET VOContractRecv = " & dblVORecv & _
                  " WHERE ProjectCode = '" & cls00Regional.String_Filter(pStrProjectCode) & "' "
            cls00Connection.UpdateData(strSql)

            ' Total Received amount by ratio
            dblTotalRecv = dblOrgContractRecv + dblVORecv

            strSql = "UPDATE m12Project SET DirectReceipt = " & dblTotalRecv & _
                  " WHERE ProjectCode = '" & cls00Regional.String_Filter(pStrProjectCode) & "' "
            cls00Connection.UpdateData(strSql)

        Catch ex As Exception
            MsgBox("<z12Project.Project_Recalc_ClientBilling> " & Err.Description)
        End Try
    End Sub

    Public Sub Project_Recalc_Budget(ByVal pStrProjectCode As String)
        ' To Calculate Org Budget, VO Budget, Total Budget amount from Project Cost Detail
        Try
            Dim dblOrgBudget As Double = 0, dblAddnBudget As Double = 0, dblTotalBudget As Double = 0, _
                dsTemp As DataSet = Nothing, strSql As String = ""

            dsTemp = cls00Connection.getDataSet("SELECT SUM(TotalBudget) AS OrgBudget, " & _
                    "SUM(AddnBudget) AS AddnBudget FROM m12ProjectCostDet WHERE " & _
                    " ProjectCode = '" & cls00Regional.String_Filter(pStrProjectCode) & "'")

            If RowCount(dsTemp) > 0 Then
                dblOrgBudget = dblOrgBudget + Val(GetDsValue(dsTemp, "OrgBudget"))
                dblAddnBudget = dblAddnBudget + Val(GetDsValue(dsTemp, "AddnBudget"))
            End If

            dblTotalBudget = dblOrgBudget + dblAddnBudget

            strSql = "UPDATE m12Project SET BudgetTotal = " & dblTotalBudget & ", " & _
                     "OrgBudget = " & dblOrgBudget & ", AddnBudget = " & dblAddnBudget & " " & _
                     "WHERE ProjectCode = '" & cls00Regional.String_Filter(pStrProjectCode) & "' "
            cls00Connection.UpdateData(strSql)

            dsTemp.Clear()
        Catch ex As Exception
            MsgBox("<z12Project.Project_Recalc_Budget> " & Err.Description)
        End Try
    End Sub

    Function m12VariationOrder_CalVOContractValue(ByVal PSprojectCode As String) As Double
        Try
            Dim LSsql As String, LRs12VariationOrder As New DataSet
            LSsql = "SELECT SUM(VOValue) AS VOValue FROM m12VariationOrder WHERE ProjectCode = '" _
                  & cls00Regional.String_Filter(PSprojectCode) & "' AND (SubContractID = '' OR SubContractID IS NULL) " _
                  & "AND Status = 'P' "
            LRs12VariationOrder = cls00Connection.getDataSet(LSsql)

            If RowCount(LRs12VariationOrder) <= 0 Then
                m12VariationOrder_CalVOContractValue = 0
            Else
                m12VariationOrder_CalVOContractValue = Val(GetDsValue(LRs12VariationOrder, "VOValue"))
            End If
            LRs12VariationOrder.Clear()
            LRs12VariationOrder.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.m12VariationOrder_CalVOContractValue> " & Err.Description)
            m12VariationOrder_CalVOContractValue = 0
        End Try
    End Function

    Public Sub Project_Recalculate_Dics(ByVal vProject As String)
        Try
            Dim vTable As String
            Dim vSql As String
            Dim vCostType() As String
            Dim vTable1() As String
            Dim i As Integer
            Dim vTemp As New DataSet
            Dim vTempVal As Double

            vCostType = Split("'MAT','MC','SC','LB','OT'", ",")
            vTable = "m12Project"
            vTable1 = Split("AmountMaterialDics,AmountMachineryDics,AmountSubConDics,AmountLabourDics,OtherAmountDics", ",")

            For i = 0 To 4
                vTemp = cls00Connection.getDataSet("SELECT SUM(BaseAmt) as V FROM m12ProjectTransaction WHERE COSTTYPE = " & vCostType(i) & _
                    " AND m12ProjectTransaction.ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' AND MODULEX = 'DICS' ")
                If RowCount(vTemp) <= 0 Then
                    vTempVal = 0
                Else
                    vTempVal = Val(GetDsValue(vTemp, "v"))
                End If

                vTemp.Clear() : vTemp.Dispose()

                vSql = "UPDATE m12Project SET " & vTable1(i) & " = " & vTempVal & _
                    " WHERE m12Project.ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' "
                cls00Connection.UpdateData(vSql)
            Next i
        Catch ex As Exception
            MsgBox("<z12Project.m12VariationOrder_CalVOContractValue> " & Err.Description)
        End Try
    End Sub

    Public Sub Project_ImportTrans(ByVal vProject As String, Optional ByVal vCostCode As String = "", Optional ByVal vImportDetail As String = "")
        Dim vTable As String
        Dim vSql As String

        If vImportDetail <> "" Then
            vTable = "m12ProjectCostDet"
            vSql = "INSERT INTO m12ProjectCostDet(ProjectCode, DetailCode,EntryDate) " & _
                "SELECT DISTINCT ProjectCode, CostCode, Convert(DateTime,'" & Now & "',103) " & _
                "FROM m12ProjectTransaction " & _
                "WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' and CostCode not IN " & _
                "(SELECT DetailCode From m12ProjectCostDet Where ProjectCode = '" & cls00Regional.String_Filter(vProject) & "')"
            'Ignore UnitMs
        ElseIf vCostCode = "" Then
            vTable = "m12ProjectMaterial"
            vSql = "INSERT INTO m12ProjectMaterial(ProjectCode, MaterialCode) " & _
                "SELECT DISTINCT ProjectCode, MaterialCode  from m12ProjectTransaction " & _
                "Where ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' and MaterialCode not IN " & _
                "(SELECT MaterialCode From m12ProjectMaterial Where ProjectCode = '" & cls00Regional.String_Filter(vProject) & "')"
        Else
            vTable = "m12ProjectCostDetMaterial"
            vSql = "INSERT INTO m12ProjectCostDetMaterial(ProjectCode, DetailCode, MaterialCode) " & _
                "SELECT DISTINCT ProjectCode, CostCode, MaterialCode  from m12ProjectTransaction " & _
                "Where ProjectCode = '" & cls00Regional.String_Filter(vProject) & "' and CostCode = '" & cls00Regional.String_Filter(vCostCode) & "' " & _
                "and MaterialCode not IN " & _
                "(SELECT MaterialCode From m12ProjectCostDetMaterial Where ProjectCode = '" & _
                  cls00Regional.String_Filter(vProject) & "' and DetailCode = '" & cls00Regional.String_Filter(vCostCode) & "')"
        End If
        cls00Connection.UpdateData(vSql)
    End Sub

    Function ProjectCostDet_Exist(ByVal vDetail As String, ByVal vProject As String) As Boolean
        Try
            Dim DS As New DataSet
            DS = cls00Connection.getDataSet("SELECT * FROM m12ProjectCostDet " & _
                        " WHERE DetailCode = '" & cls00Regional.String_Filter(vDetail) & "'" & _
                        " AND ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'")

            If RowCount(DS) <= 0 Then
                ProjectCostDet_Exist = False
            Else
                ProjectCostDet_Exist = True
            End If
            DS.Clear()
            DS.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.ProjectCostDet_Exist> " & Err.Description)
            ProjectCostDet_Exist = False
        End Try
    End Function

    Function MaterialCatalog_Exist(ByVal vMaterialCatalog As String) As Boolean
        Try
            Dim vpDs12MaterialCatalog = New DataSet
            vpDs12MaterialCatalog = cls00Connection.getDataSet("SELECT * FROM m12MaterialCatalog WHERE StockId = '" & cls00Regional.String_Filter(vMaterialCatalog) & "'")

            If RowCount(vpDs12MaterialCatalog) <= 0 Then
                MaterialCatalog_Exist = False
            Else
                MaterialCatalog_Exist = True
            End If
            vpDs12MaterialCatalog.Clear()
            vpDs12MaterialCatalog.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.MaterialCatalog_Exist> " & Err.Description)
            MaterialCatalog_Exist = False
        End Try
    End Function

    Sub m12SubContract_Recal_PoVal(ByVal vSubContractID As String)
        Try
            Dim LSsql As String

            LSsql = "UPDATE m12SubContract SET PoVal = (SELECT SUM(B.ValueOriginal) FROM m02Po A, m02PoDet B " & _
                "WHERE A.PoNumber=B.PoNumber AND A.PostStatus='P' AND B.SubCode='PROJ' AND ltrim(rtrim(B.SubType))='SC' " & _
                "AND B.RefType=m12SubContract.ProjectCode AND B.SubContractID=m12SubContract.SubContractID) " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            cls00Connection.UpdateData(LSsql)

            LSsql = "UPDATE m12SubContract SET PoVal = 0 " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' AND PoVal IS NULL "
            cls00Connection.UpdateData(LSsql)

            LSsql = "UPDATE m12SubContract SET PoPaid = 0 " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' AND PoPaid IS NULL "
            cls00Connection.UpdateData(LSsql)

            LSsql = "UPDATE m12SubContract SET PoBal = PoVal - PoPaid " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            cls00Connection.UpdateData(LSsql)

            LSsql = "UPDATE m12SubContract SET ContractNett = ISNULL(ContractVal,0)+ISNULL(VoVal,0)-ISNULL(PoVal,0) " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            cls00Connection.UpdateData(LSsql)
        Catch ex As Exception
            MsgBox("<z12Project.m12SubContract_Recal_PoVal> " & Err.Description)
        End Try
    End Sub

    Function m12SubContract_ClaimOpen(ByVal vSubContractID As String) As Double
        Try
            Dim LSsql As String
            Dim vDsTemp As New DataSet

            LSsql = "SELECT ClaimOpen FROM m12SubContract WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            vDsTemp = cls00Connection.getDataSet(LSsql)

            If RowCount(vDsTemp) <= 0 Then
                m12SubContract_ClaimOpen = 0
            Else
                m12SubContract_ClaimOpen = Val(GetDsValue(vDsTemp, "ClaimOpen"))
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.m12SubContract_ClaimOpen> " & Err.Description)
            m12SubContract_ClaimOpen = 0
        End Try
    End Function

    Sub m12SubContract_Recal_Approve(ByVal vSubContractID As String, ByVal vCertID As String)
        Try
            Dim LSsql As String

            LSsql = "UPDATE m12SubContract SET ClaimApprov = (SELECT CompleteVal FROM m12SubClaim " & _
                "WHERE SubContractID=m12SubContract.SubContractID AND Status='A' AND CertID = '" & cls00Regional.String_Filter(vCertID) & "') " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            cls00Connection.UpdateData(LSsql)

            LSsql = "UPDATE m12SubContract SET RetenApprov = (SELECT RetenVal FROM m12SubClaim " & _
                "WHERE SubContractID=m12SubContract.SubContractID AND Status='A' AND CertID = '" & cls00Regional.String_Filter(vCertID) & "') " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            cls00Connection.UpdateData(LSsql)

            LSsql = "UPDATE m12SubContract SET ClaimApprov = 0 " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' AND ClaimApprov IS NULL "
            cls00Connection.UpdateData(LSsql)

            LSsql = "UPDATE m12SubContract SET RetenApprov = 0 " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' AND RetenApprov IS NULL "
            cls00Connection.UpdateData(LSsql)

        Catch ex As Exception
            MsgBox("<z12Project.m12SubContract_Recal_Approve> " & Err.Description)
        End Try
    End Sub

    Function MaterialGroup_Exist(ByVal vMaterialGroup As String) As Boolean
        MaterialGroup_Exist = False
        If vMaterialGroup = "" Then Exit Function
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("SELECT GroupName FROM m12MaterialGroup WHERE GroupName = N'" & cls00Regional.String_Filter(vMaterialGroup) & "'")

            If RowCount(ds) <= 0 Then
                MaterialGroup_Exist = False
            Else
                MaterialGroup_Exist = True
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.m12SubContract_Recal_Approve> " & Err.Description)
        End Try
    End Function

    Function StockID_Exist(ByVal stockid As String) As Boolean
        StockID_Exist = False
        If stockid = "" Then Exit Function
        Try
            Dim DS As New DataSet
            DS = cls00Connection.getDataSet("SELECT * FROM m12MaterialCatalog WHERE stockid = N'" & cls00Regional.String_Filter(stockid & "") & "'")

            If RowCount(DS) <= 0 Then
                StockID_Exist = False
            Else
                StockID_Exist = True
            End If

            DS.Clear()
            DS.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.StockID_Exist> " & Err.Description)

        End Try
    End Function

    Sub BudgetAdjTrans_Update_Reverse(ByVal vEventReference As String, ByVal vEventReferenceDetailCode As String, ByVal vEventReferenceMaterialCode As String, ByVal SourceTable As String, ByVal SourceSQLID As String, ByVal action As String)
        If SourceTable = "" Or Val(SourceSQLID) = 0 Then Exit Sub
        Dim StrSum As String = "SELECT sum(BudGetAdjQty)as qty,sum(BudGetAdjAMT)as amt FROM m12BudGetAdjTrans where 1=1 and status='P' "
        If vEventReference <> "" Then
            StrSum = StrSum & " AND ProjectCode='" & cls00Regional.String_Filter(vEventReference) & "' "
        End If
        If vEventReferenceDetailCode <> "" Then
            StrSum = StrSum & " AND DetailCode='" & cls00Regional.String_Filter(vEventReferenceDetailCode) & "' "
        End If
        If vEventReferenceMaterialCode <> "" Then
            StrSum = StrSum & " AND MaterialCode='" & cls00Regional.String_Filter(vEventReferenceMaterialCode) & "' "
        End If
        Dim DsSum As New DataSet
        DsSum = cls00Connection.getDataSet(StrSum)
        If RowCount(DsSum) <= 0 Then Exit Sub
        Select UCase(SourceTable)
            Case UCase("m12ProjectCostDet")
                cls00Connection.UpdateData("update m12ProjectCostDet set AddnBudget=" & Val(GetDsValue(DsSum, "amt")) & " where code= " & Val(SourceSQLID) & " ")
            Case UCase("m12ProjectCostDetMaterial")
                cls00Connection.UpdateData("update m12ProjectCostDetMaterial set AmtAddnBudget=" & Val(GetDsValue(DsSum, "amt")) & ",QtyAddnBudget=" & Val(GetDsValue(DsSum, "qty")) & "  where code= " & Val(SourceSQLID) & " ")
            Case UCase("m12ProjectMaterial")
                cls00Connection.UpdateData("update m12ProjectMaterial set AmtAddnBudget=" & Val(GetDsValue(DsSum, "amt")) & ",QtyAddnBudget=" & Val(GetDsValue(DsSum, "qty")) & " where code= " & Val(SourceSQLID) & " ")
        End Select
        DsSum.Clear()
        DsSum.Dispose()
    End Sub

    Function Project_Exist(ByVal vProject As String) As Boolean
        Project_Exist = False
        Try
            Dim ds As New DataSet

            ds = cls00Connection.getDataSet("SELECT * FROM m12Project WHERE ProjectCode = '" & cls00Regional.String_Filter(vProject) & "'")

            If RowCount(ds) <= 0 Then
                Project_Exist = False
            Else
                Project_Exist = True
            End If

            Exit Function
        Catch ex As Exception
            MsgBox("<z12Project.Project_Exist> " & Err.Description)
        End Try
    End Function

    Function PCheckProject(ByRef projectCode As Windows.Forms.TextBox, ByRef DetailCode As Windows.Forms.TextBox, ByRef stockid As Windows.Forms.TextBox) As Boolean
        'If change this function please change the below function named PCheckProject2
        PCheckProject = False
        Try
            Dim LSsql As String
            Dim vDsTemp As New DataSet

            ''Check ProjectCode
            If projectCode.Text <> "" Then
                LSsql = "SELECT projectcode FROM m12Project WHERE STATUS <> 'C' AND STATUS <> 'V'  and ProjectCode  = '" & cls00Regional.String_Filter(projectCode.Text) & "' "

                vDsTemp = cls00Connection.getDataSet(LSsql)
                If RowCount(vDsTemp) <= 0 Then
                    MsgBox(" Project Code Does Not Exist ! ", vbCritical)
                    projectCode.Select()
                    Exit Function
                End If
            End If

            ''Check DetailCode
            If DetailCode.Text <> "" And projectCode.Text <> "" Then
                LSsql = "SELECT * FROM m12ProjectCostDet WHERE DetailCode = '" & cls00Regional.String_Filter(DetailCode.Text) & "'" & _
                        " AND ProjectCode = '" & cls00Regional.String_Filter(projectCode.Text) & "'"

                vDsTemp = cls00Connection.getDataSet(LSsql)
                If RowCount(vDsTemp) <= 0 Then
                    MsgBox(" DetailCode Or ProjectCode Does Not Exist ! ", vbCritical)
                    DetailCode.Select()
                    Exit Function
                End If
            End If

            ''Check StockId
            If stockid.Text <> "" Then
                LSsql = "SELECT * FROM m12MaterialCatalog WHERE StockId = '" & cls00Regional.String_Filter(stockid.Text) & "'"

                vDsTemp = cls00Connection.getDataSet(LSsql)
                If RowCount(vDsTemp) <= 0 Then
                    MsgBox(" Item Does Not Exist ! ", vbCritical)
                    stockid.Select()
                    Exit Function
                End If
            End If

            vDsTemp.Clear() : vDsTemp.Dispose()

            PCheckProject = True

        Catch ex As Exception
            MsgBox("<z12Project.PCheckProject> " & Err.Description)
        End Try
    End Function
    Function PCheckProject2(ByRef projectCode As String, ByRef DetailCode As String, ByRef stockid As String) As Boolean
        PCheckProject2 = False
        Try
            Dim LSsql As String
            Dim vDsTemp As New DataSet

            ''Check ProjectCode
            If projectCode <> "" Then
                LSsql = "SELECT projectcode FROM m12Project WHERE STATUS <> 'C' AND STATUS <> 'V'  and ProjectCode  = '" & cls00Regional.String_Filter(projectCode) & "' "

                vDsTemp = cls00Connection.getDataSet(LSsql)
                If RowCount(vDsTemp) <= 0 Then
                    'MsgBox(" Project Code Does Not Exist ! ", vbCritical)
                    Exit Function
                End If
            End If

            ''Check DetailCode
            If DetailCode <> "" And projectCode <> "" Then
                LSsql = "SELECT * FROM m12ProjectCostDet WHERE DetailCode = '" & cls00Regional.String_Filter(DetailCode) & "'" & _
                        " AND ProjectCode = '" & cls00Regional.String_Filter(projectCode) & "'"

                vDsTemp = cls00Connection.getDataSet(LSsql)
                If RowCount(vDsTemp) <= 0 Then
                    'MsgBox(" DetailCode Or ProjectCode Does Not Exist ! ", vbCritical)
                    Exit Function
                End If
            End If

            ''Check StockId
            If stockid <> "" Then
                LSsql = "SELECT * FROM m12MaterialCatalog WHERE StockId = '" & cls00Regional.String_Filter(stockid) & "'"

                vDsTemp = cls00Connection.getDataSet(LSsql)
                If RowCount(vDsTemp) <= 0 Then
                    'MsgBox(" Item Does Not Exist ! ", vbCritical)
                    Exit Function
                End If
            End If

            vDsTemp.Clear() : vDsTemp.Dispose()

            PCheckProject2 = True

        Catch ex As Exception
            MsgBox("<z12Project.PCheckProject> " & Err.Description)
        End Try
    End Function


    Sub ProjectTrans_Add(ByVal vProjectCode As String, _
             ByVal vMaterialCode As String, _
             ByVal vCostCode As String, _
             ByVal vPeriodGl As String, _
             ByVal vPeriodCal As String, _
             ByVal vModuleX As String, _
             ByVal vReferenceDate As Date, _
             ByVal vReference As String, _
             ByVal vCostType As String, _
             ByVal vContactType As String, _
             ByVal vContactId As String, _
             ByVal vDescription As String, _
             ByVal vUnitMs As String, _
             ByVal vQuantity As Double, _
             ByVal vAmount As Double, _
             Optional ByVal vSubCode As String = "", _
             Optional ByVal vCompanyNo As String = "", _
             Optional ByVal vSrcModule As String = "", _
             Optional ByVal vSrcSqlCode As Long = 0,
              Optional ByVal vExchangeRate As Double = 0)
        Try
            'Retrive for the company no connection info
            Dim vSqlConStr As String = ""
            If vCompanyNo <> "" Then
                vSqlConStr = cls00Connection.setConnStrReturn(vpSqlServer, vCompanyNo)
                If vSqlConStr = "" Then Exit Sub
            End If

            'Use the current connection info
            If vSqlConStr = "" Then vSqlConStr = vpConnStr

            Dim vRsStr As String

            Dim vBaseAmt As Decimal = CDec(vAmount) * vExchangeRate
            'Dim vBaseAmt As Decimal = vAmount
            'Add in SrcModule & SrcSqlCode into SQL command
            vRsStr = "INSERT INTO m12ProjectTransaction " & _
                        "(ProjectCode, " & _
                         "DetailCode, " & _
                         "MaterialCode, " & _
                         "CostCode, " & _
                         "EntryDate, " & _
                         "ActionX, " & _
                         "PeriodAcct, " & _
                         "PeriodCalendar, " & _
                         "ModuleX, " & _
                         "ReferenceDate, " & _
                         "Reference, " & _
                         "CostType, " & _
                         "ContactType, " & _
                         "ContactId, " & _
                         "Description, " & _
                         "UnitMs, " & _
                         "Quantity, " & _
                         "Amount, " & _
                         "AmountBudget," & _
                         "SubCode, SrcModule, SrcSqlCode,ExchangeRate,BaseAmt ) VALUES "

            vRsStr = vRsStr & "('" & cls00Regional.String_Filter(vProjectCode) & "', " & _
                              " '', '" & cls00Regional.String_Filter(vMaterialCode) & "', " & _
                              " '" & cls00Regional.String_Filter(vCostCode) & "', " & _
                              " CONVERT(DATETIME, '" & Now() & "', 103), " & _
                              " 'U', '" & cls00Regional.String_Filter(vPeriodGl) & "', " & _
                              " '" & cls00Regional.String_Filter(vPeriodCal) & "', " & _
                              " '" & cls00Regional.String_Filter(vModuleX) & "', " & _
                              " CONVERT(DATETIME, '" & vReferenceDate & "', 103), " & _
                              " '" & cls00Regional.String_Filter(vReference) & "', " & _
                              " '" & cls00Regional.String_Filter(vCostType) & "', " & _
                              " '" & cls00Regional.String_Filter(vContactType) & "', " & _
                              " '" & cls00Regional.String_Filter(vContactId) & "', " & _
                              " '" & cls00Regional.String_Filter(Left(vDescription, 500)) & "', " & _
                              " '" & cls00Regional.String_Filter(vUnitMs) & "', " & _
                              " '" & vQuantity & "', '" & vAmount & "', '0', " & _
                              " '" & cls00Regional.String_Filter(vSubCode) & "', '" & vSrcModule & "', " & _
                              " '" & vSrcSqlCode & "'," & vExchangeRate & "," & vBaseAmt & ") "

            cls00Connection.UpdateData(vRsStr, vSqlConStr)

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Sub ProjectTrans_Delete(ByVal vReference As String, Optional ByVal vCompanyNo As String = "")
        Try
            'Retrive for the company no connection info
            Dim vSqlConStr As String = ""
            If vCompanyNo <> "" Then
                vSqlConStr = cls00Connection.setConnStrReturn(vpSqlServer, vCompanyNo)
                If vSqlConStr = "" Then Exit Sub
            End If
            'Use the current connection info
            If vSqlConStr = "" Then vSqlConStr = vpConnStr

            cls00Connection.UpdateData("DELETE FROM m12ProjectTransaction WHERE Reference = '" & vReference & "'", vSqlConStr)

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Sub m12SubContract_Recal_Paid(ByVal vSubContractID As String)
        Try
            Dim LSsql As String
            Dim vRsTemp As New DataSet

            '1, Claim Paid
            Dim LNclaimPaid As Double
            LNclaimPaid = 0

            ' Get Claim Paid from Payment
            LSsql = "SELECT SUM(B.ValueBase) as sClaimPaid FROM m02Payv A, m02PayvDet B " & _
                "WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' AND B.SubCode='PROJ' AND ltrim(rtrim(B.SubType))='SC' " & _
                "AND B.SubContractID='" & cls00Regional.String_Filter(vSubContractID) & "' AND B.ClaimReten='C' "
            vRsTemp = cls00Connection.getDataSet(LSsql)
            If RowCount(vRsTemp) > 0 Then LNclaimPaid = LNclaimPaid + Val(GetDsValue(vRsTemp, "sClaimPaid"))
            vRsTemp.Clear()
            ' Get Claim Paid from Payable (without PO)
            LSsql = "SELECT SUM(B.ValueBase) as sClaimPaid FROM m02Payable A, m02PayableDet B " & _
                "WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' AND B.SubCode='PROJ' AND ltrim(rtrim(B.SubType))='SC' " & _
                "AND B.SubContractID='" & cls00Regional.String_Filter(vSubContractID) & "' AND B.PoCode IS NULL " 'AND B.ClaimReten='C'
            vRsTemp = cls00Connection.getDataSet(LSsql)
            If RowCount(vRsTemp) > 0 Then LNclaimPaid = LNclaimPaid + Val(GetDsValue(vRsTemp, "sClaimPaid"))
            vRsTemp.Clear()
            ' Get Claim Paid from Journal
            LSsql = "SELECT SUM(B.DebitBase-B.CreditBase) as sClaimPaid FROM m02Jrnv A, m02JrnvDet B " & _
                "WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' AND B.Sub='PROJ' AND ltrim(rtrim(B.SubType))='SC' " & _
                "AND B.SubContractID='" & cls00Regional.String_Filter(vSubContractID) & "' AND B.ClaimReten='C' "
            vRsTemp = cls00Connection.getDataSet(LSsql)
            If RowCount(vRsTemp) > 0 Then LNclaimPaid = LNclaimPaid + Val(GetDsValue(vRsTemp, "sClaimPaid"))
            vRsTemp.Clear()
            ' Update Claim Paid Value
            LSsql = "UPDATE m12SubContract SET ClaimPaid = " & LNclaimPaid & " " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            cls00Connection.UpdateData(LSsql)

            LSsql = "UPDATE m12SubContract SET ClaimOpen = 0 " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' AND ClaimOpen IS NULL "
            cls00Connection.UpdateData(LSsql)

            ' Recal Claim Paid Value
            LSsql = "UPDATE m12SubContract SET ClaimPaid = ClaimPaid + ClaimOpen " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            cls00Connection.UpdateData(LSsql)


            '2, Reten Paid
            Dim LNretenPaid As Double
            LNretenPaid = 0

            vRsTemp.Clear()
            ' Get Claim Paid from Payment
            LSsql = "SELECT SUM(-B.ValueBase) as sRetenPaid FROM m02Payv A, m02PayvDet B " & _
                "WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' AND B.SubCode='PROJ' AND ltrim(rtrim(B.SubType))='SC' " & _
                "AND B.SubContractID='" & cls00Regional.String_Filter(vSubContractID) & "' AND B.ClaimReten='R' "
            vRsTemp = cls00Connection.getDataSet(LSsql)
            If RowCount(vRsTemp) > 0 Then LNretenPaid = LNretenPaid + Val(GetDsValue(vRsTemp, "sRetenPaid"))
            vRsTemp.Clear()
            ' Get Claim Paid from Journal
            LSsql = "SELECT SUM(-(B.DebitBase-B.CreditBase)) as sRetenPaid FROM m02Jrnv A, m02JrnvDet B " & _
                "WHERE A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P' AND B.Sub='PROJ' AND ltrim(rtrim(B.SubType))='SC' " & _
                "AND B.SubContractID='" & cls00Regional.String_Filter(vSubContractID) & "' AND B.ClaimReten='R' "
            vRsTemp = cls00Connection.getDataSet(LSsql)
            If RowCount(vRsTemp) > 0 Then LNretenPaid = LNretenPaid + Val(GetDsValue(vRsTemp, "sRetenPaid"))
            vRsTemp.Clear()
            LSsql = "UPDATE m12SubContract SET RetenPaid = " & LNretenPaid & " " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            cls00Connection.UpdateData(LSsql)

            LSsql = "UPDATE m12SubContract SET RetenOpen = 0 " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' AND RetenOpen IS NULL "
            cls00Connection.UpdateData(LSsql)

            ' Recal Reten Paid Value
            LSsql = "UPDATE m12SubContract SET RetenPaid = RetenPaid + RetenOpen " & _
                "WHERE SubContractID = '" & cls00Regional.String_Filter(vSubContractID) & "' "
            cls00Connection.UpdateData(LSsql)
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    ' Update VO Paid Value when Update/Reverse of Payment Voucher
    Public Sub pUpdateVOPaidValue(ByVal PSprojectCode As String, ByVal PScustCode As String, _
        ByVal PSvoNumber As String, ByVal PSsubConID As String, ByVal PNpaidValue As Double, _
        ByVal PSaction As String)
        Try
            Dim LSsql As String, LRs12VariationOrder As New DataSet

            LSsql = "SELECT * FROM m12VariationOrder " _
                  & "WHERE ProjectCode = '" & cls00Regional.String_Filter(PSprojectCode) & "' " _
                  & "AND CustCode = '" & cls00Regional.String_Filter(PScustCode) & "' " _
                  & "AND VONos = '" & cls00Regional.String_Filter(PSvoNumber) & "' " _
                  & "AND SubContractID = '" & cls00Regional.String_Filter(PSsubConID) & "' "
            LRs12VariationOrder = cls00Connection.getDataSet(LSsql)

            If RowCount(LRs12VariationOrder) > 0 Then
                Dim VPaidValue As Double = Val(GetDsValue(LRs12VariationOrder, "PaidValue"))
                If PSaction = "U" Then 'UPDATE
                    VPaidValue = Val(GetDsValue(LRs12VariationOrder, "PaidValue")) + Val(PNpaidValue)
                Else 'REVERSE
                    VPaidValue = Val(GetDsValue(LRs12VariationOrder, "PaidValue")) - Val(PNpaidValue)
                End If
                cls00Connection.UpdateData("UPDATE m12VariationOrder SET PaidValue=" & VPaidValue & " WHERE CODE =" & GetDsValue(LRs12VariationOrder, "CODE"))
            End If
            LRs12VariationOrder.Clear()
            LRs12VariationOrder.Dispose()

        Catch ex As Exception
            MsgBox("<z02Payable.m12SubContract_Recal_Paid> " & ex.Message)
        End Try
    End Sub

    Sub Calc_TotContrVal(ByVal vCode As String)
        Try
            Dim ds As New DataSet, dblTotal As Double = 0
            ds = cls00Connection.getDataSet("SELECT * FROM m12SubContractDet WHERE Code = '" & vCode & "' ")
            dblTotal = Val(GetDsValue(ds, "OContrVal")) + Val(GetDsValue(ds, "VoContrVal"))
            cls00Connection.UpdateData("UPDATE m12SubContractDet SET TotContrVal = '" & dblTotal & "' WHERE Code ='" & vCode & "' ")

            dblTotal = 0
            dblTotal = Val(GetDsValue(ds, "CertValue")) + Val(GetDsValue(ds, "CertVo"))
            cls00Connection.UpdateData("UPDATE m12SubContractDet SET TotalCert = '" & dblTotal & "' WHERE Code = '" & vCode & "' ")

            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.Calc_SubContrTotalContrVal> " & ex.Message)
        End Try
    End Sub

    Sub Calc_SubContrHeader(ByVal vCode As Integer)
        Try
            Dim dsTotalValue As New DataSet, dsHeader As New DataSet, dblTotal As Double = 0

            dsHeader = cls00Connection.getDataSet("SELECT * FROM m12SubContract WHERE Code ='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(OContrVal AS DECIMAL(18,2))) as SumValue FROM m12SubContractDet WHERE SubContractID = '" & GetDsValue(dsHeader, "SubContractID") & "'")
            cls00Connection.UpdateData("UPDATE m12SubContract SET ContractVal='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "' WHERE Code='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(VoContrVal AS DECIMAL(18,2))) as SumValue FROM m12SubContractDet WHERE SubContractID = '" & GetDsValue(dsHeader, "SubContractID") & "'")
            cls00Connection.UpdateData("UPDATE m12SubContract SET VoVal='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "' WHERE Code='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(TotContrVal AS DECIMAL(18,2))) as SumValue FROM m12SubContractDet WHERE SubContractID = '" & GetDsValue(dsHeader, "SubContractID") & "'")
            cls00Connection.UpdateData("UPDATE m12SubContract SET ContractNett='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "' WHERE Code='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(CertValue AS DECIMAL(18,2))) as SumValue FROM m12SubContractDet WHERE SubContractID = '" & GetDsValue(dsHeader, "SubContractID") & "'")
            cls00Connection.UpdateData("UPDATE m12SubContract SET ClaimApprov='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "' WHERE Code='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(CertVo AS DECIMAL(18,2))) as SumValue FROM m12SubContractDet WHERE SubContractID = '" & GetDsValue(dsHeader, "SubContractID") & "'")
            cls00Connection.UpdateData("UPDATE m12SubContract SET ClaimApprovVo='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "' WHERE Code='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(TotalCert AS DECIMAL(18,2))) as SumValue FROM m12SubContractDet WHERE SubContractID = '" & GetDsValue(dsHeader, "SubContractID") & "'")
            cls00Connection.UpdateData("UPDATE m12SubContract SET ClaimApprovTtl='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "' WHERE Code='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(OrigApprRetnVal AS DECIMAL(18,2))) AS SumValue FROM m12SubContractDet WHERE SubContractID = '" & GetDsValue(dsHeader, "SubContractID") & "'")
            cls00Connection.UpdateData("UPDATE m12SubContract SET ApprovOrigContrRetenVal='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "' WHERE Code='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(VOApprRetnVal AS DECIMAL(18,2))) as SumValue FROM m12SubContractDet WHERE SubContractID = '" & GetDsValue(dsHeader, "SubContractID") & "'")
            cls00Connection.UpdateData("UPDATE m12SubContract SET ApprovVORetenVal='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "' WHERE Code='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(VORetnVal AS DECIMAL(18,2))) AS SumValue " _
                    & "FROM m12VariationOrder WHERE SubContractID = '" & GetDsValue(dsHeader, "SubContractID") & "'")
            cls00Connection.UpdateData("UPDATE m12SubContract SET " _
                    & "VORetenVal='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "' WHERE Code='" & vCode & "'")

            cls00Connection.UpdateData("UPDATE m12SubContract SET " _
                    & "OrigContrRetenVal=(RetentionPercent/100)*ContractVal WHERE Code='" & vCode & "'")

            cls00Connection.UpdateData("UPDATE m12SubContract SET " _
                    & "RetenVal=OrigContrRetenVal+VORetenVal, " _
                    & "RetenApprov=ApprovOrigContrRetenVal+ApprovVORetenVal WHERE Code='" & vCode & "'")

            dsTotalValue.Clear()
            dsTotalValue.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.Calc_SubContrHeader> " & ex.Message)
        End Try
    End Sub

    Sub Calc_VariationHeader(ByVal vCode As Integer)
        Try
            Dim dsTotalValue As New DataSet, dsHeader As New DataSet, dblTotal As Double = 0

            dsHeader = cls00Connection.getDataSet("SELECT * FROM m12VariationOrder WHERE Code ='" & vCode & "' ")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(VoContrVal AS DECIMAL(18,2))) AS SumValue, " _
                         & "SUM(CAST(ApprVOVal AS DECIMAL(18,2))) AS SumValue2, " _
                         & "SUM(CAST(ApprVORetnVal AS DECIMAL(18,2))) AS SumVOApprRetnVal " _
                         & "FROM m12VariationOrderDet WHERE VoNos = '" & GetDsValue(dsHeader, "VoNos") & "' ")
            cls00Connection.UpdateData("UPDATE m12VariationOrder SET " _
                    & "VoValue='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "', " _
                    & "VoApprValue=" & Val(GetDsValue(dsTotalValue, "SumValue2")) & ", " _
                    & "VOApprRetnVal=" & Val(GetDsValue(dsTotalValue, "SumVOApprRetnVal")) & ", " _
                    & "VORetnVal=(RetentionPercent/100)*VOValue " _
                    & "WHERE Code='" & vCode & "' ")

            dsTotalValue.Clear()
            dsTotalValue.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.Calc_VariationHeader> " & ex.Message)
        End Try
    End Sub

    Sub Calc_VariationRequestHeader(ByVal vCode As Integer)
        Try
            Dim dsTotalValue As New DataSet, dsHeader As New DataSet, dblTotal As Double = 0

            dsHeader = cls00Connection.getDataSet("SELECT * FROM m12VariationOrderReq WHERE Code ='" & vCode & "'")

            dsTotalValue = cls00Connection.getDataSet("SELECT SUM(CAST(VoContrVal AS DECIMAL(18,2))) as SumValue,SUM(CAST(ApprVOVal AS DECIMAL(18,2))) as SumValue2 FROM m12VariationOrderReqDet WHERE VoNos = '" & GetDsValue(dsHeader, "VoNos") & "'")
            cls00Connection.UpdateData("UPDATE m12VariationOrderReq SET VoValue='" & Val(GetDsValue(dsTotalValue, "SumValue")) & "',VoApprValue=" & Val(GetDsValue(dsTotalValue, "SumValue2")) & " WHERE Code='" & vCode & "'")

            dsTotalValue.Clear()
            dsTotalValue.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.Calc_VariationRequestHeader> " & ex.Message)
        End Try
    End Sub

    Function SubContractCostDet_Exist(ByVal vDetail As String) As Boolean
        Try
            Dim DS As New DataSet
            DS = cls00Connection.getDataSet("SELECT * FROM m12subcontractdet  " & _
                        " WHERE costdetail = '" & cls00Regional.String_Filter(vDetail) & "' ")

            If RowCount(DS) <= 0 Then
                SubContractCostDet_Exist = False
            Else
                SubContractCostDet_Exist = True
            End If
            DS.Clear()
            DS.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.SubContractCostDet_Exist> " & Err.Description)
            SubContractCostDet_Exist = False
        End Try
    End Function

    Function CostDettail_Exist(ByVal vDetail As String) As Boolean
        Try
            Dim DS As New DataSet
            DS = cls00Connection.getDataSet("SELECT * FROM m12ProjectCostDet WHERE DetailCode='" & cls00Regional.String_Filter(vDetail) & "' ")

            If RowCount(DS) <= 0 Then
                CostDettail_Exist = False
            Else
                CostDettail_Exist = True
            End If
            DS.Clear()
            DS.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.SubContractCostDet_Exist> " & Err.Description)
            CostDettail_Exist = False
        End Try
    End Function

    Function VariationOrderCostDet_Exist(ByVal vDetail As String, Optional ByVal vVO As String = "") As Boolean
        Try
            Dim DS As New DataSet
            Dim str As String = ""
            str = "SELECT * FROM m12VariationOrderDet  " & _
                       " WHERE costdetail = '" & cls00Regional.String_Filter(vDetail) & "' "
            If vVO <> "" Then
                str = str & " and VONos='" & cls00Regional.String_Filter(vVO) & "'"
            End If

            DS = cls00Connection.getDataSet(str)
            If RowCount(DS) <= 0 Then
                VariationOrderCostDet_Exist = False
            Else
                VariationOrderCostDet_Exist = True
            End If
            DS.Clear()
            DS.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.VariationOrderCostDet_Exist> " & Err.Description)
            VariationOrderCostDet_Exist = False
        End Try
    End Function

    Sub Recalculate_Sum_SubContractDet_CERTSCVO_VO(ByVal vDetSql As String)
        If vDetSql = "" Or Val(vDetSql) = 0 Then Exit Sub
        Dim SumStr As String = "", ds As New DataSet
        Dim dblQty As Double = 0, dblValue As Double = 0, dblRetention As Double = 0

        ' Part 1 - SubContract Approved Certified Qty, Value, Retention
        SumStr = "SELECT SUM(B.ScApprIncQty) AS X, SUM(B.ScApprIncValue) AS Y, SUM(B.ScApprIncRetn) AS Z " _
              & "FROM m12SubClaim A, m12SubClaimDet B WHERE A.CertId = B.CertId AND A.Status = 'P' " _
              & "AND B.Type = 'O' AND B.SubContDetSql = '" & cls00Regional.String_Filter(vDetSql) & "' "

        dblQty = 0 : dblValue = 0
        ds = cls00Connection.getDataSet(SumStr)
        If RowCount(ds) > 0 Then
            dblQty = Val(GetDsValue(ds, "X"))
            dblValue = Val(GetDsValue(ds, "Y"))
            dblRetention = Val(GetDsValue(ds, "Z"))
        End If
        ds.Clear()
        cls00Connection.UpdateData("UPDATE m12SubContractDet SET CertQty = " & dblQty & ", " _
                & "CertValue = " & dblValue & ", OrigApprRetnVal = " & dblRetention & " " _
                & "WHERE Code = " & vDetSql & " ")

        ' Part 2 - Variation Order Approved Certified Qty, Value, Retention
        SumStr = "SELECT SUM(b.VoApprIncQty) AS X, SUM(b.VOApprIncValue) AS Y, SUM(B.VOApprIncRetn) AS Z " _
            & "FROM m12SubClaim A, m12SubClaimDet B WHERE A.CertId = B.CertId AND A.Status='P' " _
            & "AND B.Type = 'V' AND B.SubContDetSql = '" & cls00Regional.String_Filter(vDetSql) & "' "

        dblQty = 0 : dblValue = 0
        ds = cls00Connection.getDataSet(SumStr)
        If RowCount(ds) > 0 Then
            dblQty = Val(GetDsValue(ds, "X"))
            dblValue = Val(GetDsValue(ds, "Y"))
            dblRetention = Val(GetDsValue(ds, "Z"))
        End If
        ds.Clear()
        cls00Connection.UpdateData("UPDATE m12SubContractDet SET CertVoQty = " & dblQty & ", " _
                & "CertVO = " & dblValue & ", VOApprRetnVal = " & dblRetention & " WHERE Code = " & vDetSql & " ")

        ' Part 3 - Variation Order Qty, Value
        SumStr = "SELECT SUM(B.Qty) AS X, SUM(B.VoContrVal) AS Y " _
               & "FROM m12VariationOrder A, m12VariationOrderDet B WHERE A.VONos = B.VONos AND A.Status = 'P' " _
               & "AND B.SourceSqlID='" & cls00Regional.String_Filter(vDetSql) & "' "
        dblQty = 0 : dblValue = 0
        ds = cls00Connection.getDataSet(SumStr)
        If RowCount(ds) > 0 Then
            dblQty = Val(GetDsValue(ds, "X"))
            dblValue = Val(GetDsValue(ds, "Y"))
        End If

        ds.Clear()
        ds.Dispose()
        cls00Connection.UpdateData("UPDATE m12SubContractDet SET VoQty = " & dblQty & ", " _
                & "VoContrVal = " & dblValue & " WHERE Code = " & vDetSql & " ")
    End Sub

    Sub Recalculate_Sum_VoDet(ByVal vDetSql As String)
        If vDetSql = "" Or Val(vDetSql) = 0 Then Exit Sub
        Dim strSql As String = "", ds As New DataSet
        Dim dblQty As Double = 0, dblValue As Double = 0, dblRetention As Double = 0
        ' Variation Order Approved Certified Qty, Value, Retention
        strSql = "SELECT SUM(B.VoApprIncQty) AS X, SUM(B.VoApprIncValue) AS Y, SUM(B.VOApprIncRetn) AS Z " _
            & "FROM m12SubClaim A, m12SubClaimDet B WHERE A.CertId = B.CertId AND B.Type = 'V' " _
            & "AND A.Status = 'P' AND B.VODetSql = '" & cls00Regional.String_Filter(vDetSql) & "' "

        dblQty = 0 : dblValue = 0
        ds = cls00Connection.getDataSet(strSql)
        If RowCount(ds) > 0 Then
            dblQty = Val(GetDsValue(ds, "X"))
            dblValue = Val(GetDsValue(ds, "Y"))
            dblRetention = Val(GetDsValue(ds, "Z"))
        End If

        cls00Connection.UpdateData("UPDATE m12VariationOrderDet SET ApprVOQty = " & dblQty & ", " _
            & "ApprVOVal = " & dblValue & ", ApprVORetnVal = " & dblRetention & " WHERE Code = " & vDetSql & " ")

        Call Calc_VariationHeader(cls00Common.pGetSqlCode("m12VariationOrder", "VoNos", cls00Common.pGetFiledValue("m12VariationOrderDet", "VoNos", "Code", vDetSql, vpConnStr), vpConnStr))

        ds.Clear()
        ds.Dispose()

    End Sub

    Sub Recalculate_SubClaim_HeaderValue(ByVal vCertID As String)
        If vCertID = "" Then Exit Sub

        cls00Connection.UpdateData("UPDATE A SET A.ApprIncrementOrigAmt=B.SCApprIncValue, " & _
                                   "A.ApprIncrementVOAmt=B.VOApprIncValue, " & _
                                   "A.CurrApprovedIncrm=B.SCApprIncValue + B.VOApprIncValue, " & _
                                   "A.RetnIncrementOrigAmt=B.SCApprIncRetn, " & _
                                   "A.RetnIncrementVOAmt=B.VOApprIncRetn, " & _
                                   "A.CurrRetentionIncrm=B.SCApprIncRetn + B.VOApprIncRetn " & _
                                   "FROM m12SubClaim As A INNER JOIN " & _
                                   "(SELECT CertID, IsNull(SUM(SCApprIncValue), 0) SCApprIncValue, IsNull(SUM(VOApprIncValue), 0) VOApprIncValue, " & _
                                   "IsNull(SUM(SCApprIncRetn), 0) SCApprIncRetn,IsNull(SUM(VOApprIncRetn), 0) VOApprIncRetn " & _
                                   "FROM m12SubClaimDet GROUP BY CertID) B ON A.CertID=B.CertID " & _
                                   "WHERE A.CertID='" & cls00Regional.String_Filter(vCertID) & "'"
                                   )

        Dim SubContractID As String = cls00Common.pGetFiledValue("m12SubClaim", "SubContractId", "CertId", vCertID, vpConnStr)
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m12SubContract WHERE SubContractId='" & cls00Regional.String_Filter(SubContractID) & "'")
        If RowCount(dsTmp) > 0 Then
            Dim ApprCompleteOrigAmt As Double = 0, ApprCompleteVOAmt As Double = 0, _
                RetnTotalOrigAmt As Double = 0, RetnTotalVOAmt As Double = 0

            Dim ds As DataSet = cls00Connection.getDataSet("SELECT SUM(ApprIncrementOrigAmt) AS ApprCompleteOrigAmt, SUM(ApprIncrementVOAmt) AS ApprCompleteVOAmt, " & _
                "SUM(RetnIncrementOrigAmt) AS RetnTotalOrigAmt, SUM(RetnIncrementVOAmt) AS RetnTotalVOAmt " & _
                "FROM m12SubClaim WHERE (Status='P' OR Status='O') " & _
                "AND SubContractId='" & cls00Regional.String_Filter(SubContractID) & "' " & _
                "AND Code<=(SELECT Code FROM m12SubClaim " & _
                "WHERE CertId='" & cls00Regional.String_Filter(vCertID) & "')")
            If RowCount(ds) > 0 Then
                ApprCompleteOrigAmt = Val(GetDsValue(ds, "ApprCompleteOrigAmt"))
                ApprCompleteVOAmt = Val(GetDsValue(ds, "ApprCompleteVOAmt"))
                RetnTotalOrigAmt = Val(GetDsValue(ds, "RetnTotalOrigAmt"))
                RetnTotalVOAmt = Val(GetDsValue(ds, "RetnTotalVOAmt"))
            End If

            ds.Clear()
            ds.Dispose()

            Dim ApprCompleteOrigPct As Double = 0
            If Val(GetDsValue(dsTmp, "ContractVal")) <> 0 Then
                ApprCompleteOrigPct = ApprCompleteOrigAmt / Val(GetDsValue(dsTmp, "ContractVal")) * 100
            End If

            ' ORIG AMT
            cls00Connection.UpdateData("UPDATE m12SubClaim SET ApprCompleteOrigAmt=" & ApprCompleteOrigAmt & ", " & _
                "ApprCompleteVOAmt=" & ApprCompleteVOAmt & ", " & _
                "CompleteVal=" & ApprCompleteOrigAmt + ApprCompleteVOAmt & ", " & _
                "ApprCompleteOrigPct=" & ApprCompleteOrigPct & " WHERE CertId ='" & vCertID & "' ")

            ' RETENTION AMT
            cls00Connection.UpdateData("UPDATE m12SubClaim SET RetnTotalCertOrigAmt=" & RetnTotalOrigAmt & ", " & _
                                       "RetnTotalCertVOAmt=" & RetnTotalVOAmt & ", " & _
                                       "TtlRetentionValue=" & RetnTotalOrigAmt + RetnTotalVOAmt & " " & _
                                       "WHERE CertId ='" & vCertID & "' ")
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Sub

    Sub Recalculate_ProjectClaim_HeaderValue(ByVal vClaimID As String)
        If vClaimID = "" Then Exit Sub
        Dim SumStr As String = "", ds As New DataSet
        Dim ProjApprIncValue As Double = 0, VOApprIncValue As Double = 0, ProjApprIncRetn As Double = 0, _
            VOApprIncRetn As Double = 0

        SumStr = "SELECT SUM(b.ProjApprIncValue) AS X, SUM(b.ProjApprIncRetn) AS Y " & _
            "FROM m12ProjectClaim A, m12ProjectClaimDet B " & _
            "WHERE a.ClaimId=b.ClaimId AND (a.Status='P' OR a.Status='O' OR a.Status='S') AND b.Type='O' " & _
            "AND b.ClaimId='" & cls00Regional.String_Filter(vClaimID) & "' "
        ProjApprIncValue = 0 : ProjApprIncRetn = 0
        ds = cls00Connection.getDataSet(SumStr)
        If RowCount(ds) > 0 Then
            ProjApprIncValue = Val(GetDsValue(ds, "X"))
            ProjApprIncRetn = Val(GetDsValue(ds, "Y"))
        End If
        ds.Clear()

        SumStr = "SELECT SUM(b.VOApprIncValue) AS X, SUM(b.VOApprIncRetn) AS Y " & _
            "FROM m12ProjectClaim A, m12ProjectClaimDet B " & _
            "WHERE a.ClaimId=b.ClaimId AND (a.Status='P' OR a.Status='O') AND b.Type='V' " & _
            "AND b.ClaimId='" & cls00Regional.String_Filter(vClaimID) & "' "
        VOApprIncValue = 0 : VOApprIncRetn = 0
        ds = cls00Connection.getDataSet(SumStr)
        If RowCount(ds) > 0 Then
            VOApprIncValue = Val(GetDsValue(ds, "X"))
            VOApprIncRetn = Val(GetDsValue(ds, "Y"))
        End If
        ds.Clear()

        cls00Connection.UpdateData("UPDATE m12ProjectClaim SET ApprIncrementOrigAmt=" & ProjApprIncValue & ", " & _
            "ApprIncrementVOAmt=" & VOApprIncValue & ", " & _
            "CurrApprovedIncrm=" & ProjApprIncValue + VOApprIncValue & ", " & _
            "RetnIncrementOrigAmt=" & ProjApprIncRetn & ", " & _
            "RetnIncrementVOAmt=" & VOApprIncRetn & ", " & _
            "CurrRetentionIncrm=" & ProjApprIncRetn + VOApprIncRetn & " " & _
            "WHERE ClaimId ='" & vClaimID & "' ")

        ds.Clear()
        ds.Dispose()
    End Sub

    Function CheckCostDetProject_Exist(ByVal costdetail As String, Optional ByVal projectcode As String = "") As Boolean
        CheckCostDetProject_Exist = False
        If costdetail = "" Then Exit Function
        Try
            Dim ds As New DataSet, str As String
            str = "select * from m12subcontract A,m12subcontractdet B where a.subcontractid=b.subcontractid and b.costdetail='" & cls00Regional.String_Filter(costdetail) & "' "
            If projectcode <> "" Then
                str = str & " and a.ProjectCode='" & cls00Regional.String_Filter(projectcode) & "' "
            End If
            ds = cls00Connection.getDataSet(str)
            If RowCount(ds) > 0 Then
                CheckCostDetProject_Exist = True
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z12Project.CheckCostDetProject_Exist> " & Err.Description)
        End Try
    End Function

    Public Sub Accounting_Update4SubPROJ_Recalculate(ByVal vModule As String, ByVal vProject As String, ByVal vDetailCode As String, ByVal vMaterial As String)
        If vModule = "" Or vProject = "" Then Exit Sub
        Dim DS As New DataSet
        Select Case vModule
            Case "APIN"

                'recal Project CostDet Material----------------------------------------

                If vDetailCode <> "" And vMaterial <> "" Then
                    DS.Clear() : DS = cls00Connection.getDataSet("SELECT * FROM m12ProjectCostDetMaterial  WHERE ProjectCode = '" & vProject & "' AND DetailCode = '" & vDetailCode & "' and materialcode='" & vMaterial & "' ")
                    If RowCount(DS) <= 0 Then
                        DS.Clear()
                        DS = cls00Connection.getDataSet("SELECT * FROM m12MaterialCatalog WHERE StockId='" & cls00Regional.Nothing_toString(vMaterial) & "'")
                        Dim vDescription As String = "", vUnitMs As String = ""
                        If RowCount(DS) > 0 Then
                            vDescription = GetDsValue(DS, "Description")
                            vUnitMs = GetDsValue(DS, "UnitMs")
                        End If
                        DS.Clear()
                        Dim intSqlCode As Integer = cls00Common.InitSqlCode("m12ProjectCostDetMaterial", "MaterialCode", "EntryStaff", vpStaffId, vpConnStr)
                        Dim strSql As String = "UPDATE m12ProjectCostDetMaterial set " & _
                                                    " ProjectCode=@txtProjectCode , " & _
                                                    " DetailCode=@txtDetailCode ," & _
                                                    " MaterialCode=@txtMaterialCode, " & _
                                                    " UnitMs=@txtUnitMs , " & _
                                                    " Description=@txtDescription , " & _
                                                    " ValueContractOriginal=@txtValueContractOriginal , " & _
                                                    " QtyPo=@txtQtyPo , " & _
                                                    " AmtPo=@txtAmtPo , " & _
                                                    " QtyAp=@txtQtyAp , " & _
                                                    " AmtAp=@txtAmtAp , " & _
                                                    " QtyPoAp=@txtQtyPoAp , " & _
                                                    " AmtPoAp=@txtAmtPoAp , " & _
                                                    " QtyPayv=@txtQtyPayv , " & _
                                                    " AmtPayv=@txtAmtPayv , " & _
                                                    " QtyJrnv=@txtQtyJrnv , " & _
                                                    " AmtJrnv=@txtAmtJrnv , " & _
                                                    " QtyOthers=@txtQtyOthers , " & _
                                                    " AmtOthers=@txtAmtOthers , " & _
                                                    " QtyTotal=@txtQtyTotal , " & _
                                                    " AmtTotal=@txtAmtTotal , " & _
                                                    " ActualQtyTtl=@txtActualQtyTtl , " & _
                                                    " ActualAmtTtl=@txtActualAmtTtl , " & _
                                                    " QtyBudget=@txtQtyBudget , " & _
                                                    " AmtBudget=@txtAmtBudget , " & _
                                                     " vovalue=@txtvovalue , " & _
                                                    " QtyAddnBudget=@txtQtyAddnBudget , " & _
                                                    " AmtAddnBudget=@txtAmtAddnBudget , " & _
                                                    " ENTRYSTAFF=@txtENTRYSTAFF   , " & _
                                                    " ENTRYDATE=@txtENTRYDATE   , " & _
                                                    " LASTADDEDITSTAFF=@txtLASTADDEDITSTAFF  , " & _
                                                    " LASTADDEDITDATE=@txtLASTADDEDITDATE,   " & _
                                                    " AmtSubConPo  = 0, " & _
                                                    " AmtSubConClaim = 0, " & _
                                                    " QtySubConPo = 0, " & _
                                                    " QtySubConClaim = 0 " & _
                                                    " WHERE CODE =@CODE "
                        'Establish Connection
                        Dim conn As New SqlConnection(vpConnStr)
                        conn.Open()

                        ' Create SQL Command
                        Dim cmdSql As SqlCommand = conn.CreateCommand()
                        cmdSql.CommandText = strSql

                        ' Add Command Parameters 
                        cmdSql.Parameters.Add(New SqlParameter("@txtProjectCode", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtDetailCode", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtMaterialCode", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtUnitMs", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtDescription", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtValueContractOriginal", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyPo", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtPo", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyAp", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtAp", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyPoAp", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtPoAp", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyPayv", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtPayv", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyJrnv", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtJrnv", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyOthers", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtOthers", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyTotal", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtTotal", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtActualQtyTtl", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtvovalue", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtActualAmtTtl", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyAddnBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtAddnBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtENTRYSTAFF", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtENTRYDATE", SqlDbType.DateTime))
                        cmdSql.Parameters.Add(New SqlParameter("@txtLASTADDEDITSTAFF", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtLASTADDEDITDATE", SqlDbType.DateTime))
                        cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))
                        ' Set Parameter Values
                        cmdSql.Parameters("@txtProjectCode").Value = vProject
                        cmdSql.Parameters("@txtDetailCode").Value = vDetailCode
                        cmdSql.Parameters("@txtMaterialCode").Value = vMaterial
                        cmdSql.Parameters("@txtUnitMs").Value = vUnitMs
                        cmdSql.Parameters("@txtDescription").Value = vDescription
                        cmdSql.Parameters("@txtValueContractOriginal").Value = 0
                        cmdSql.Parameters("@txtQtyPo").Value = 0
                        cmdSql.Parameters("@txtAmtPo").Value = 0
                        cmdSql.Parameters("@txtQtyAp").Value = 0
                        cmdSql.Parameters("@txtAmtAp").Value = 0
                        cmdSql.Parameters("@txtQtyPoAp").Value = 0
                        cmdSql.Parameters("@txtAmtPoAp").Value = 0
                        cmdSql.Parameters("@txtQtyPayv").Value = 0
                        cmdSql.Parameters("@txtAmtPayv").Value = 0
                        cmdSql.Parameters("@txtQtyJrnv").Value = 0
                        cmdSql.Parameters("@txtAmtJrnv").Value = 0
                        cmdSql.Parameters("@txtQtyOthers").Value = 0
                        cmdSql.Parameters("@txtAmtOthers").Value = 0
                        cmdSql.Parameters("@txtQtyTotal").Value = 0
                        cmdSql.Parameters("@txtAmtTotal").Value = 0
                        cmdSql.Parameters("@txtActualQtyTtl").Value = 0
                        cmdSql.Parameters("@txtActualAmtTtl").Value = 0
                        cmdSql.Parameters("@txtQtyBudget").Value = 0
                        cmdSql.Parameters("@txtAmtBudget").Value = 0
                        cmdSql.Parameters("@txtvovalue").Value = 0
                        cmdSql.Parameters("@txtQtyAddnBudget").Value = 0
                        cmdSql.Parameters("@txtAmtAddnBudget").Value = 0
                        cmdSql.Parameters("@txtENTRYSTAFF").Value = vpStaffId
                        cmdSql.Parameters("@txtENTRYDATE").Value = Now
                        cmdSql.Parameters("@txtLASTADDEDITSTAFF").Value = vpStaffId
                        cmdSql.Parameters("@txtLASTADDEDITDATE").Value = Now
                        cmdSql.Parameters("@code").Value = intSqlCode
                        ' Execute Query
                        cmdSql.ExecuteNonQuery()
                        ' Close Connection 
                        If (conn.State = ConnectionState.Open) Then
                            conn.Close()
                        End If
                    End If
                    Call cls12Project.Project_Recalculate(vProject, vDetailCode)
                End If




                'recal Project CostDet--------------------------------------------
                If vDetailCode <> "" Then
                    DS.Clear() : DS = cls00Connection.getDataSet("SELECT * FROM m12ProjectCostDet WHERE ProjectCode = '" & vProject & "' and detailcode='" & vDetailCode & "'")
                    If RowCount(DS) <= 0 Then
                        Dim vAddOn As String = "N"
                        DS.Clear()
                        DS = cls00Connection.getDataSet("select status from m12project where projectcode ='" & cls00Regional.String_Filter(vProject) & "'")
                        If RowCount(DS) > 0 Then
                            If GetDsValue(DS, "status") = "P" Then
                                vAddOn = "Y"
                            End If
                        End If
                        DS.Clear()
                        Dim intSqlCode As Integer = cls00Common.InitSqlCode("m12ProjectCostDet", "DetailCode", "EntryStaff", vpStaffId, vpConnStr)
                        Dim strSql As String = "UPDATE m12ProjectCostDet set " & _
                                 " ProjectCode=@txtProjectCode , " & _
                                 " DetailCode=@txtDetailCode ," & _
                                 " xLevel=@txtxLevel, " & _
                                  " ADDON=@TXTADDON, " & _
                                 " BilledValue=@txtBilledValue , " & _
                                 " Description=@txtDescription , " & _
                                 " ValueContractOriginal=@txtValueContractOriginal , " & _
                                 " TotalBudget=@txtTotalBudget , " & _
                                 " AddnBudget=@txtAddnBudget , " & _
                                 " ActualCostToDate=@txtActualCostToDate , " & _
                                 " CostToDate=@txtCostToDate , " & _
                                  " vovalue=@txtvovalue , " & _
                                 " Comments=@txtComments , " & _
                                 " ENTRYSTAFF=@txtENTRYSTAFF   , " & _
                                 " ENTRYDATE=@txtENTRYDATE   , " & _
                                 " LASTADDEDITSTAFF=@txtLASTADDEDITSTAFF  , " & _
                                 " LASTADDEDITDATE=@txtLASTADDEDITDATE,   " & _
                                 " Status = 'O', " & _
                                 " LabourSummary = 0, " & _
                                 " LabourAp = 0, " & _
                                 " LabourBudget = 0, " & _
                                 " LabourPo = 0, " & _
                                 " LabourJrnv = 0, " & _
                                 " LabourPayv = 0, " & _
                                 " LabourPoAp = 0, " & _
                                 " LabourSubConPo = 0, " & _
                                 " LabourSubConClaim = 0, " & _
                                 " LabourOthers = 0, " & _
                                 " MaterialSummary = 0, " & _
                                 " MaterialAp = 0, " & _
                                 " MaterialBudget = 0, " & _
                                 " MaterialPo = 0, " & _
                                 " MaterialJrnv = 0, " & _
                                 " MaterialPayv = 0, " & _
                                 " MaterialPoAp = 0, " & _
                                 " MaterialSubConPo = 0, " & _
                                 " MaterialSubConClaim = 0, " & _
                                 " MaterialOthers = 0, " & _
                                 " MachinerySummary = 0, " & _
                                 " MachineryAp = 0, " & _
                                 " MachineryBudget = 0, " & _
                                 " MachineryPo = 0, " & _
                                 " MachineryJrnv = 0, " & _
                                 " MachineryPayv = 0, " & _
                                 " MachineryPoAp = 0, " & _
                                 " MachinerySubConPo = 0, " & _
                                 " MachinerySubConClaim = 0, " & _
                                 " MachineryOthers = 0, " & _
                                 " SubConSummary = 0, " & _
                                 " SubConAp = 0, " & _
                                 " SubConBudget = 0, " & _
                                 " SubConPo = 0, " & _
                                 " SubConJrnv = 0, " & _
                                 " SubConPayv = 0, " & _
                                 " SubConPoAp = 0, " & _
                                 " SubConSubConPo = 0, " & _
                                 " SubConSubConClaim = 0, " & _
                                 " SubConOthers = 0, " & _
                                 " OthersSummary = 0, " & _
                                 " OthersAp = 0, " & _
                                 " OthersBudget = 0, " & _
                                 " OthersPo = 0, " & _
                                 " OthersJrnv = 0, " & _
                                 " OthersPayv = 0, " & _
                                 " OthersPoAp = 0, " & _
                                 " OthersSubConPo = 0, " & _
                                 " OthersSubConClaim = 0, " & _
                                 " OthersOthers = 0 " & _
                                 " WHERE CODE =@CODE "

                        'Establish Connection
                        Dim conn As New SqlConnection(vpConnStr)
                        conn.Open()

                        ' Create SQL Command
                        Dim cmdSql As SqlCommand = conn.CreateCommand()
                        cmdSql.CommandText = strSql

                        ' Add Command Parameters 
                        cmdSql.Parameters.Add(New SqlParameter("@txtProjectCode", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtDetailCode", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtxLevel", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@TXTADDON", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtBilledValue", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtDescription", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtValueContractOriginal", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtTotalBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAddnBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtActualCostToDate", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtCostToDate", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtVovalue", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtComments", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtENTRYSTAFF", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtENTRYDATE", SqlDbType.DateTime))
                        cmdSql.Parameters.Add(New SqlParameter("@txtLASTADDEDITSTAFF", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtLASTADDEDITDATE", SqlDbType.DateTime))
                        cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))
                        ' Set Parameter Values

                        cmdSql.Parameters("@txtProjectCode").Value = vProject
                        cmdSql.Parameters("@txtDetailCode").Value = vDetailCode
                        cmdSql.Parameters("@txtxLevel").Value = ""
                        cmdSql.Parameters("@TXTADDON").Value = vAddOn
                        cmdSql.Parameters("@txtBilledValue").Value = 0
                        cmdSql.Parameters("@txtDescription").Value = ""
                        cmdSql.Parameters("@txtValueContractOriginal").Value = 0
                        cmdSql.Parameters("@txtTotalBudget").Value = 0
                        cmdSql.Parameters("@txtAddnBudget").Value = 0
                        cmdSql.Parameters("@txtActualCostToDate").Value = 0
                        cmdSql.Parameters("@txtCostToDate").Value = 0
                        cmdSql.Parameters("@txtvovalue").Value = 0
                        cmdSql.Parameters("@txtComments").Value = ""
                        cmdSql.Parameters("@txtENTRYSTAFF").Value = vpStaffId
                        cmdSql.Parameters("@txtENTRYDATE").Value = Now
                        cmdSql.Parameters("@txtLASTADDEDITSTAFF").Value = vpStaffId
                        cmdSql.Parameters("@txtLASTADDEDITDATE").Value = Now
                        cmdSql.Parameters("@code").Value = intSqlCode
                        ' Execute Query
                        cmdSql.ExecuteNonQuery()
                        ' Close Connection 
                        If (conn.State = ConnectionState.Open) Then
                            conn.Close()
                        End If
                    End If
                    Call cls12Project.Project_Recalculate(vProject, "1")
                End If




                'recal project material--------------------------------------------

                If vMaterial <> "" Then
                    DS.Clear() : DS = cls00Connection.getDataSet("SELECT * FROM m12ProjectMaterial  WHERE ProjectCode = '" & vProject & "' and materialcode='" & vMaterial & "'")
                    If RowCount(DS) <= 0 Then
                        DS.Clear()
                        Dim vUnitMs As String = ""
                        DS = cls00Connection.getDataSet("SELECT * FROM m12MaterialCatalog WHERE StockID='" & cls00Regional.Nothing_toString(vMaterial) & "' ")
                        If RowCount(DS) > 0 Then
                            vUnitMs = GetDsValue(DS, "UnitMs")
                        End If
                        DS.Clear()
                        Dim intSqlCode As Integer = cls00Common.InitSqlCode("m12ProjectMaterial", "MaterialCode", "EntryStaff", vpStaffId, vpConnStr)
                        Dim strSql As String = "UPDATE m12ProjectMaterial set " & _
                                 " ProjectCode=@txtProjectCode , " & _
                                 " MaterialCode=@txtMaterialCode, " & _
                                 " UnitMs=@txtUnitMs , " & _
                                 " QtyPo=@txtQtyPo , " & _
                                 " AmtPo=@txtAmtPo , " & _
                                 " QtyAp=@txtQtyAp , " & _
                                 " AmtAp=@txtAmtAp , " & _
                                 " QtyPoAp=@txtQtyPoAp , " & _
                                 " AmtPoAp=@txtAmtPoAp , " & _
                                 " QtyPayv=@txtQtyPayv , " & _
                                 " AmtPayv=@txtAmtPayv , " & _
                                 " QtyJrnv=@txtQtyJrnv , " & _
                                 " AmtJrnv=@txtAmtJrnv , " & _
                                 " QtyOthers=@txtQtyOthers , " & _
                                 " AmtOthers=@txtAmtOthers , " & _
                                 " QtyTotal=@txtQtyTotal , " & _
                                 " AmtTotal=@txtAmtTotal , " & _
                                 " ActualQtyTtl=@txtActualQtyTtl , " & _
                                 " ActualAmtTtl=@txtActualAmtTtl , " & _
                                 " QtyBudget=@txtQtyBudget , " & _
                                 " AmtBudget=@txtAmtBudget , " & _
                                 " QtyAddnBudget=@txtQtyAddnBudget , " & _
                                 " AmtAddnBudget=@txtAmtAddnBudget , " & _
                                 " ENTRYSTAFF=@txtENTRYSTAFF   , " & _
                                 " ENTRYDATE=@txtENTRYDATE   , " & _
                                 " LASTADDEDITSTAFF=@txtLASTADDEDITSTAFF  , " & _
                                 " LASTADDEDITDATE=@txtLASTADDEDITDATE,   " & _
                                 " AmtSubConPo  = 0, " & _
                                 " AmtSubConClaim = 0, " & _
                                 " QtySubConPo = 0, " & _
                                 " QtySubConClaim = 0 " & _
                                 " WHERE CODE =@CODE "
                        'Establish Connection
                        Dim conn As New SqlConnection(vpConnStr)
                        conn.Open()
                        ' Create SQL Command
                        Dim cmdSql As SqlCommand = conn.CreateCommand()
                        cmdSql.CommandText = strSql

                        ' Add Command Parameters 
                        cmdSql.Parameters.Add(New SqlParameter("@txtProjectCode", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtMaterialCode", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtUnitMs", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyPo", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtPo", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyAp", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtAp", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyPoAp", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtPoAp", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyPayv", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtPayv", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyJrnv", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtJrnv", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyOthers", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtOthers", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyTotal", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtTotal", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtActualQtyTtl", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtActualAmtTtl", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtQtyAddnBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtAmtAddnBudget", SqlDbType.Decimal))
                        cmdSql.Parameters.Add(New SqlParameter("@txtENTRYSTAFF", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtENTRYDATE", SqlDbType.DateTime))
                        cmdSql.Parameters.Add(New SqlParameter("@txtLASTADDEDITSTAFF", SqlDbType.NVarChar))
                        cmdSql.Parameters.Add(New SqlParameter("@txtLASTADDEDITDATE", SqlDbType.DateTime))
                        cmdSql.Parameters.Add(New SqlParameter("@code", SqlDbType.Decimal))
                        ' Set Parameter Values

                        cmdSql.Parameters("@txtProjectCode").Value = vProject
                        cmdSql.Parameters("@txtMaterialCode").Value = vMaterial
                        cmdSql.Parameters("@txtUnitMs").Value = vUnitMs
                        cmdSql.Parameters("@txtQtyPo").Value = 0
                        cmdSql.Parameters("@txtAmtPo").Value = 0
                        cmdSql.Parameters("@txtQtyAp").Value = 0
                        cmdSql.Parameters("@txtAmtAp").Value = 0
                        cmdSql.Parameters("@txtQtyPoAp").Value = 0
                        cmdSql.Parameters("@txtAmtPoAp").Value = 0
                        cmdSql.Parameters("@txtQtyPayv").Value = 0
                        cmdSql.Parameters("@txtAmtPayv").Value = 0
                        cmdSql.Parameters("@txtQtyJrnv").Value = 0
                        cmdSql.Parameters("@txtAmtJrnv").Value = 0
                        cmdSql.Parameters("@txtQtyOthers").Value = 0
                        cmdSql.Parameters("@txtAmtOthers").Value = 0
                        cmdSql.Parameters("@txtQtyTotal").Value = 0
                        cmdSql.Parameters("@txtAmtTotal").Value = 0
                        cmdSql.Parameters("@txtActualQtyTtl").Value = 0
                        cmdSql.Parameters("@txtActualAmtTtl").Value = 0
                        cmdSql.Parameters("@txtQtyBudget").Value = 0
                        cmdSql.Parameters("@txtAmtBudget").Value = 0
                        cmdSql.Parameters("@txtQtyAddnBudget").Value = 0
                        cmdSql.Parameters("@txtAmtAddnBudget").Value = 0
                        cmdSql.Parameters("@txtENTRYSTAFF").Value = vpStaffId
                        cmdSql.Parameters("@txtENTRYDATE").Value = Now
                        cmdSql.Parameters("@txtLASTADDEDITSTAFF").Value = vpStaffId
                        cmdSql.Parameters("@txtLASTADDEDITDATE").Value = Now
                        cmdSql.Parameters("@code").Value = intSqlCode
                        ' Execute Query
                        cmdSql.ExecuteNonQuery()
                        ' Close Connection 
                        If (conn.State = ConnectionState.Open) Then
                            conn.Close()
                        End If
                    End If
                    Call cls12Project.Project_Recalculate(vProject, , "1")
                End If

                'recal project--------------------------------------------------------
                Call cls12Project.Project_Recalculate(vProject)
                Call cls12Project.Project_Recalculate_Dics(vProject)
                cls00Connection.UpdateData("update m12project set RecalculateDate=convert(datetime,'" & Now & "',103) where PROJECTCODE='" & vProject & "'")

            Case "ARIN"

            Case "RECV"

            Case "PAYV"

            Case "JRNV"

        End Select
    End Sub
End Class
