Imports System.Data.SqlClient

Public Class z00GST
    Public Function m02Period_CurrentPeriod_GstType() As String
        Try
            Dim currentPeriod = Format(Today, "yyyyMM")
            Return m02Period_GstType(currentPeriod)
        Catch ex As Exception
            Throw New Exception("Error occurred in m02Period_CurrentPeriod_GstType " & ex.Message)
        End Try
    End Function
    Public Function m02Period_GstType(ByVal pCalPeriod As String) As String
        On Error GoTo ErrorHandle
        m02Period_GstType = ""

        If vpConnStr = "" Then Return ""
        Dim vDstemp As DataSet

        vDstemp = cls00Connection.getDataSet("SELECT GstType FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "' ", vpConnStr)
        If vDstemp.Tables(0).Rows.Count > 0 Then
            m02Period_GstType = vDstemp.Tables(0).Rows(0)!GstType.ToString
        End If

        vDstemp.Clear()
        vDstemp.Dispose()
        Exit Function
ErrorHandle:
        If Err.Number <> 0 Then
            Throw New Exception("Error occurred in m02Period_GstType " & Err.Description)
        End If
    End Function
    Public Function m02Period_GstRate(ByVal pCalPeriod As String) As Double
        On Error GoTo ErrorHandle
        m02Period_GstRate = 0

        If vpConnStr = "" Then Return 0
        Dim vDstemp As DataSet

        vDstemp = cls00Connection.getDataSet("SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "' ", vpConnStr)
        If vDstemp.Tables(0).Rows.Count > 0 Then
            m02Period_GstRate = Val(vDstemp.Tables(0).Rows(0)!GstRate.ToString)
        End If

        vDstemp.Clear()
        vDstemp.Dispose()
        Exit Function
ErrorHandle:
        If Err.Number <> 0 Then
            Throw New Exception("Error occurred in m02Period_GstRate " & Err.Description)
        End If
    End Function

    Public Function m02Period_GstSubTaxCode(ByVal pCalPeriod As String) As String
        On Error GoTo ErrorHandle
        Dim LSsql As String = "", vDsTemp As DataSet
        m02Period_GstSubTaxCode = ""

        LSsql = "SELECT * FROM m02Period WHERE CalendarPeriod = '" & pCalPeriod & "' "
        vDsTemp = cls00Connection.getDataSet(LSsql, vpConnStr)
        If vDsTemp.Tables(0).Rows.Count > 0 Then
            m02Period_GstSubTaxCode = vDsTemp.Tables(0).Rows(0)!SubTaxCode.ToString
        End If
        vDsTemp.Clear()
        vDsTemp.Dispose()

        Exit Function
ErrorHandle:
        If Err.Number <> 0 Then
            MsgBox("Error occurred in m02Period_GstSubTaxCode " & Err.Description)
        End If
    End Function

    Function Gst_Exist(ByVal vGst As String) As Boolean
        On Error GoTo ErrorHandle

        Gst_Exist = False

        Dim vDsTemp As New DataSet
        Dim sqlStr As String = "SELECT * FROM m01TaxType WHERE TaxType = '" & cls00Regional.String_Filter(vGst) & "' "
        If vppTaxCountry.Trim <> "" Then sqlStr = sqlStr & " and Country=N'" & cls00Regional.String_Filter(vppTaxCountry) & "'"
        vDsTemp = cls00Connection.getDataSet(sqlStr)
        If vDsTemp.Tables(0).Rows.Count <= 0 Then Exit Function

        Gst_Exist = True

        vpSearchItem1 = GetDsValue(vDsTemp, "TaxType")
        vpSearchItem2 = GetDsValue(vDsTemp, "TaxRatePct")
        vpSearchItem4 = GetDsValue(vDsTemp, "TaxCode")
        vpSearchItem3 = GetDsValue(vDsTemp, "SubTaxRate")
        vpSearchItem5 = GetDsValue(vDsTemp, "TaxBaseFactor")

        vDsTemp.Clear()
        vDsTemp.Dispose()
        Exit Function
ErrorHandle:
        If Err.Number <> 0 Then
            Throw New Exception("<Z00GST.Gst_Exist> " & Err.Description)
        End If
        Gst_Exist = False
    End Function

    Function GstSubGst_Exist(ByVal vGst As String, ByVal vSubGst As String) As Boolean
        On Error GoTo ErrorHandle
        GstSubGst_Exist = False
        Dim vDsTemp As DataSet
        Dim vRsTempsql As String
        vRsTempsql = "SELECT * FROM m01TaxType WHERE TaxType = '" & cls00Regional.String_Filter(vGst) & "' "

        If vSubGst & "" <> "" Then
            vRsTempsql = vRsTempsql & "and taxcode='" & cls00Regional.String_Filter(vSubGst) & "' "
        End If

        vDsTemp = cls00Connection.getDataSet(vRsTempsql, vpConnStr)
        If vDsTemp.Tables(0).Rows.Count <= 0 Then Exit Function

        GstSubGst_Exist = True

        '[/ANDREW] 20130125 ST201301-000148
        'vpSearchItem2 = vDsTemp.Tables(0).Rows(0)!TaxRatePct.ToString
        'vpSearchItem3 = vDsTemp.Tables(0).Rows(0)!SubTaxRate.ToString

        vpSearchItem1 = cls00Regional.Nothing_toString(vDsTemp.Tables(0).Rows(0)!TaxType.ToString)
        vpSearchItem2 = cls00Regional.Nothing_toString(vDsTemp.Tables(0).Rows(0)!TaxRatePct.ToString)
        vpSearchItem4 = cls00Regional.Nothing_toString(vDsTemp.Tables(0).Rows(0)!TaxCode.ToString)
        vpSearchItem3 = cls00Regional.Nothing_toString(vDsTemp.Tables(0).Rows(0)!SubTaxRate.ToString)
        vpSearchItem5 = cls00Regional.Nothing_toString(vDsTemp.Tables(0).Rows(0)!TaxBaseFactor.ToString) '[ANDREW/] 20130125 ST201301-000148

        vDsTemp.Clear()
        vDsTemp.Dispose()
        Exit Function
ErrorHandle:
        If Err.Number <> 0 Then
            MsgBox("<Z00GST.GstSubGst_Exist> " & Err.Description)
        End If
        GstSubGst_Exist = False
    End Function

    Public Function TaxBase_Recal(ByRef pRsDetailCode As Integer, Optional ByVal pRsHeaderVouchernumber As String = "") As Double
        TaxBase_Recal = 0
        If pRsDetailCode = 0 Then Exit Function
        Dim pRs As New DataSet, pRsH As New DataSet
        pRs = cls00Connection.getDataSet(" Select * from m02payabledet where code=" & pRsDetailCode, vpConnStr)
        If pRsHeaderVouchernumber <> "" Then
            pRsH = cls00Connection.getDataSet(" Select * from m02payable where vouchernumber='" & pRsHeaderVouchernumber & "'", vpConnStr)
        End If
        With pRs
            Dim setTaxBase As Double = 0
            If .Tables(0).Rows.Count > 0 Then
                setTaxBase = Val(.Tables(0).Rows(0)!TaxBase.ToString)

                If Val(.Tables(0).Rows(0)!TaxBase.ToString) = 0 Then
                    setTaxBase = Val(.Tables(0).Rows(0)!ValueBase.ToString)
                End If

                If setTaxBase = 0 Then
                    setTaxBase = Val(.Tables(0).Rows(0)!GSTBase.ToString) * 100 / (IIf(vppGstSrRate = 0, 5, vppGstSrRate))
                End If

                If pRsHeaderVouchernumber <> "" Then
                    If pRsH.Tables(0).Rows.Count > 0 Then
                        If .Tables(0).Rows(0)!Gst.ToString = "ME" And Val(pRsH.Tables(0).Rows(0)!MIESexrate.ToString) <> 0 Then
                            setTaxBase = cls00Regional.Number_Round(Val(.Tables(0).Rows(0)!ValueOriginal.ToString) * Val(pRsH.Tables(0).Rows(0)!MIESexrate.ToString), 2)
                        End If
                    End If
                End If
                TaxBase_Recal = setTaxBase
            End If
        End With
        pRs.Clear() : pRs.Dispose()
        pRsH.Clear() : pRsH.Dispose()
    End Function

    Function pGetGstPO(ByVal PONumber As String) As String '[chengwenkai]ST1010-72 1611 27102010
        pGetGstPO = ""
        Dim vDsTemp As New DataSet
        Dim vRsTempsql As String
        vRsTempsql = "SELECT * FROM m02Po WHERE PONumber = '" & cls00Regional.String_Filter(PONumber) & "' "

        vDsTemp = cls00Connection.getDataSet(vRsTempsql, vpConnStr)

        If vDsTemp.Tables(0).Rows.Count <= 0 Then Exit Function

        If vDsTemp.Tables(0).Rows(0)!gst.ToString <> "" Then
            pGetGstPO = vDsTemp.Tables(0).Rows(0)!gst.ToString
        End If

        vDsTemp.Clear() : vDsTemp.Dispose()
    End Function

    Function Gst_Rate(ByVal vGst As String) As Double '[chengwenkai]ST1010-72 1611 27102010
        Gst_Rate = 0
        Dim vDsTemp As New DataSet
        vDsTemp = cls00Connection.getDataSet("SELECT TaxRatePct FROM m01TaxType WHERE TaxType like '" & cls00Regional.String_Filter(vGst) & "%' ", vpConnStr)
        If vDsTemp.Tables(0).Rows.Count <= 0 Then Exit Function

        Gst_Rate = Val(vDsTemp.Tables(0).Rows(0)!TaxRatePct.ToString)

        vDsTemp.Clear() : vDsTemp.Dispose()
    End Function
    Public Function LedgerCode_Gst_Rate(ByVal pLedgerCode As String) As Decimal
        Using dsCoa = cls00Connection.getDataSet("select isnull(B.TaxRatePct,0) TaxRatePct from m02ChartOfAccounts A left join m01TaxType B on A.Gst=B.TaxType
                                                    where A.LedgerCode='" & cls00Regional.String_Filter(pLedgerCode) & "' ", vpConnStr)
            If dsCoa.Tables(0).Rows.Count <= 0 Then
                Return 0
            Else
                Return CDec(GetDsValue(dsCoa, "TaxRatePct"))
            End If
        End Using
    End Function

    'Only For IAF= Y
    Function IAF_Gst_Rate(ByVal vGst As String, ByVal vSubGst As String) As Double
        IAF_Gst_Rate = 0
        Dim vDsTemp As New DataSet
        vDsTemp = cls00Connection.getDataSet("SELECT TaxRatePct FROM m01TaxType WHERE TaxType like '" & cls00Regional.String_Filter(vGst) & "%' And TaxCode = '" & cls00Regional.String_Filter(vSubGst) & "' ", vpConnStr)
        If vDsTemp.Tables(0).Rows.Count <= 0 Then Exit Function

        IAF_Gst_Rate = Val(vDsTemp.Tables(0).Rows(0)!TaxRatePct.ToString)
        vDsTemp.Clear() : vDsTemp.Dispose()
    End Function

    Function Sub_Gst_Rate(ByVal vGst As String, ByVal vSubGst As String) As Double
        Sub_Gst_Rate = 0
        Dim vDsTemp As New DataSet
        vDsTemp = cls00Connection.getDataSet("SELECT SubTaxRate FROM m01TaxType WHERE TaxType like '" & cls00Regional.String_Filter(vGst) & "%' And TaxCode = '" & cls00Regional.String_Filter(vSubGst) & "' ", vpConnStr)
        If vDsTemp.Tables(0).Rows.Count <= 0 Then Exit Function

        Sub_Gst_Rate = Val(vDsTemp.Tables(0).Rows(0)!SubTaxRate.ToString)

        vDsTemp.Clear() : vDsTemp.Dispose()
    End Function


    Function Gst_Rate_Factor(ByVal vGst As String) As Double '[CHENGWENKAI]ST201303-112 1159 16032013
        Gst_Rate_Factor = 0
        Dim vDsTemp As New DataSet
        vDsTemp = cls00Connection.getDataSet("SELECT TaxRatePct,TAXBASEFACTOR FROM m01TaxType WHERE TaxType like '" & cls00Regional.String_Filter(vGst) & "%' ", vpConnStr)
        If vDsTemp.Tables(0).Rows.Count <= 0 Then Exit Function

        Gst_Rate_Factor = Val(vDsTemp.Tables(0).Rows(0)!TaxRatePct.ToString) * Val(vDsTemp.Tables(0).Rows(0)!TAXBASEFACTOR.ToString)

        vDsTemp.Clear() : vDsTemp.Dispose()
    End Function

    Public Sub pCalGst(ByVal pUnitOrig As Decimal, ByVal pQty As Decimal, ByVal pGstRate As Decimal, ByVal pGstInclusive As Boolean,
                       ByRef pValueOrig As Decimal, ByRef pGstValue As Decimal, ByRef pApplied As Decimal)

        If pGstInclusive Then
            pApplied = pUnitOrig * pQty
            pGstValue = Math.Round(pApplied * pGstRate / (100 + pGstRate), 2)
            pValueOrig = pApplied - pGstValue
        Else
            pValueOrig = pUnitOrig * pQty
            pGstValue = Math.Round(pValueOrig * pGstRate / 100, 2)
            pApplied = pValueOrig + pGstValue
        End If

    End Sub

End Class
